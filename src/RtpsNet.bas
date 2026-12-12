Attribute VB_Name = "RtpsNet"
Option Explicit
'===========================================================
' RtpsNet: Winsock (ws2_32.dll) を素手で呼ぶ UDP 層
'  - 64bit Office 前提 (PtrSafe / LongPtr)
'  - SOCKET は UINT_PTR なので LongPtr で受ける
'  - sockaddr_in や ip_mreq は構造体を使わずバイト配列で組む
'===========================================================

Private Declare PtrSafe Function WSAStartup Lib "ws2_32.dll" ( _
    ByVal wVersionRequested As Integer, ByRef lpWSAData As Any) As Long
Private Declare PtrSafe Function WSACleanup Lib "ws2_32.dll" () As Long
Private Declare PtrSafe Function WSAGetLastError Lib "ws2_32.dll" () As Long
Private Declare PtrSafe Function ws_socket Lib "ws2_32.dll" Alias "socket" ( _
    ByVal af As Long, ByVal sockType As Long, ByVal protocol As Long) As LongPtr
Private Declare PtrSafe Function ws_bind Lib "ws2_32.dll" Alias "bind" ( _
    ByVal s As LongPtr, ByRef addr As Any, ByVal addrLen As Long) As Long
Private Declare PtrSafe Function ws_setsockopt Lib "ws2_32.dll" Alias "setsockopt" ( _
    ByVal s As LongPtr, ByVal level As Long, ByVal optName As Long, _
    ByRef optVal As Any, ByVal optLen As Long) As Long
Private Declare PtrSafe Function ws_ioctlsocket Lib "ws2_32.dll" Alias "ioctlsocket" ( _
    ByVal s As LongPtr, ByVal cmd As Long, ByRef argp As Long) As Long
Private Declare PtrSafe Function ws_recvfrom Lib "ws2_32.dll" Alias "recvfrom" ( _
    ByVal s As LongPtr, ByRef buf As Any, ByVal bufLen As Long, ByVal flags As Long, _
    ByRef from As Any, ByRef fromLen As Long) As Long
Private Declare PtrSafe Function ws_closesocket Lib "ws2_32.dll" Alias "closesocket" ( _
    ByVal s As LongPtr) As Long
Private Declare PtrSafe Function WSAIoctl Lib "ws2_32.dll" ( _
    ByVal s As LongPtr, ByVal dwIoControlCode As Long, _
    ByRef lpvInBuffer As Any, ByVal cbInBuffer As Long, _
    ByRef lpvOutBuffer As Any, ByVal cbOutBuffer As Long, _
    ByRef lpcbBytesReturned As Long, _
    ByVal lpOverlapped As LongPtr, ByVal lpCompletionRoutine As LongPtr) As Long

Private Declare PtrSafe Function ws_sendto Lib "ws2_32.dll" Alias "sendto" ( _
    ByVal s As LongPtr, ByRef buf As Any, ByVal bufLen As Long, ByVal flags As Long, _
    ByRef toAddr As Any, ByVal toLen As Long) As Long

Private Const IP_MULTICAST_IF As Long = 9
Private Const SIO_GET_INTERFACE_LIST As Long = &H4004747F
Private Const IFACE_INFO_SIZE As Long = 76      ' INTERFACE_INFO = flags(4) + sockaddr_gen(24) x 3
Private Const IFF_UP As Long = &H1
Private Const IFF_MULTICAST As Long = &H10

Private Const AF_INET As Long = 2
Private Const SOCK_DGRAM As Long = 2
Private Const IPPROTO_IP As Long = 0
Private Const IPPROTO_UDP As Long = 17
Private Const SOL_SOCKET As Long = &HFFFF&
Private Const SO_REUSEADDR As Long = 4
Private Const SO_RCVBUF As Long = &H1002&
Private Const IP_ADD_MEMBERSHIP As Long = 12      ' winsock2 の値 (旧winsock.h の 5 ではない)
Private Const FIONBIO As Long = &H8004667E

Private Const WSAEWOULDBLOCK As Long = 10035
Private Const WSAEMSGSIZE As Long = 10040
Private Const WSAECONNRESET As Long = 10054          ' 相手のポートが閉じていた (ICMP port unreachable)
Private Const WSAENETRESET As Long = 10052           ' TTL 切れなど (ICMP)

Public Const RECV_NONE As Long = 0      ' もう届いていない
Public Const RECV_SKIP As Long = -2     ' この1件は捨てて続行
Public Const RECV_FAIL As Long = -1     ' 致命的

Private mStarted As Long
Private mLastError As Long
Private mJoined As String

Public Function LastError() As Long
    LastError = mLastError
End Function

' 直前の OpenMulticast で参加できたインターフェース
Public Function JoinedIfaces() As String
    JoinedIfaces = mJoined
End Function

' 起動中でマルチキャスト可能な IPv4 インターフェースを列挙する (カンマ区切り)
'   WSAIoctl(SIO_GET_INTERFACE_LIST) で INTERFACE_INFO の配列をもらう
Public Function LocalMulticastIfaces(ByVal s As LongPtr) As String
    Dim buf(0 To 4863) As Byte, dummy As Long, got As Long
    Dim k As Long, o As Long, fl As Long, ip As String, lst As String
    If WSAIoctl(s, SIO_GET_INTERFACE_LIST, dummy, 0, buf(0), UBound(buf) + 1, got, 0, 0) <> 0 Then
        Exit Function
    End If
    For k = 0 To got \ IFACE_INFO_SIZE - 1
        o = k * IFACE_INFO_SIZE
        fl = buf(o)                                 ' iiFlags の下位バイト (LE)
        If (fl And IFF_UP) <> 0 And (fl And IFF_MULTICAST) <> 0 Then
            ' iiAddress (sockaddr_in) は o+4 から。アドレス本体はさらに +4
            ip = buf(o + 8) & "." & buf(o + 9) & "." & buf(o + 10) & "." & buf(o + 11)
            If Len(lst) > 0 Then lst = lst & ","
            lst = lst & ip
        End If
    Next
    LocalMulticastIfaces = lst
End Function

' マルチキャストグループに参加した、ノンブロッキングの UDP ソケットを開く
'   ifaceList: 受信するインターフェースの IP (カンマ区切り)
'              "auto" = マルチキャスト可能な全インターフェース, "0.0.0.0" = OS任せ
Public Function OpenMulticast(ByVal port As Long, ByVal groupIp As String, _
                              ByVal ifaceList As String) As LongPtr
    Dim wsa(0 To 511) As Byte           ' x64 の WSADATA は 408 バイト
    Dim sa(0 To 15) As Byte             ' sockaddr_in
    Dim mreq(0 To 7) As Byte            ' ip_mreq
    Dim s As LongPtr, r As Long, opt As Long
    Dim ifs() As String, k As Long, joined As Long, why As String

    r = WSAStartup(&H202, wsa(0))
    If r <> 0 Then Err.Raise vbObjectError + 1, "RtpsNet", "WSAStartup 失敗 (" & r & ")"
    mStarted = mStarted + 1

    s = ws_socket(AF_INET, SOCK_DGRAM, IPPROTO_UDP)
    If s = -1 Then CloseAndRaise 0, "socket"

    ' 同じPCの DDS ノードも 7400 番を使っているので相乗りする
    opt = 1
    ws_setsockopt s, SOL_SOCKET, SO_REUSEADDR, opt, 4
    opt = &H400000      ' 4MB (4 * 1024 * 1024 と書くと Integer 演算で溢れる)
    ws_setsockopt s, SOL_SOCKET, SO_RCVBUF, opt, 4

    ' sockaddr_in = family(2, LE) + port(2, BE) + addr(4) + zero(8)
    sa(0) = AF_INET
    sa(2) = port \ 256
    sa(3) = port Mod 256
    If ws_bind(s, sa(0), 16) <> 0 Then CloseAndRaise s, "bind(" & port & ")"

    ' ip_mreq = グループアドレス(4) + インターフェースアドレス(4)
    If LCase$(Trim$(ifaceList)) = "auto" Then
        ifaceList = LocalMulticastIfaces(s)
        If Len(ifaceList) = 0 Then ifaceList = "0.0.0.0"
    End If
    mJoined = ""
    PutIp groupIp, mreq, 0
    ifs = Split(ifaceList, ",")
    For k = LBound(ifs) To UBound(ifs)
        If Len(Trim$(ifs(k))) > 0 Then
            PutIp Trim$(ifs(k)), mreq, 4
            If ws_setsockopt(s, IPPROTO_IP, IP_ADD_MEMBERSHIP, mreq(0), 8) = 0 Then
                joined = joined + 1
                If Len(mJoined) > 0 Then mJoined = mJoined & ", "
                mJoined = mJoined & Trim$(ifs(k))
            Else
                why = why & " " & Trim$(ifs(k)) & "(" & WSAGetLastError() & ")"
            End If
        End If
    Next
    If joined = 0 Then CloseAndRaise s, "IP_ADD_MEMBERSHIP" & why

    ' ノンブロッキングにする (待つと Excel が固まる)
    opt = 1
    If ws_ioctlsocket(s, FIONBIO, opt) <> 0 Then CloseAndRaise s, "ioctlsocket(FIONBIO)"

    OpenMulticast = s
End Function

' ユニキャスト受信用のソケットを開く。ポートが使用中なら 0 を返す (次の番号を試すため)
Public Function OpenUnicast(ByVal port As Long) As LongPtr
    Dim wsa(0 To 511) As Byte, sa(0 To 15) As Byte
    Dim s As LongPtr, r As Long, opt As Long, e As Long

    r = WSAStartup(&H202, wsa(0))
    If r <> 0 Then Err.Raise vbObjectError + 1, "RtpsNet", "WSAStartup 失敗 (" & r & ")"
    mStarted = mStarted + 1

    s = ws_socket(AF_INET, SOCK_DGRAM, IPPROTO_UDP)
    If s = -1 Then CloseAndRaise 0, "socket"
    opt = &H400000
    ws_setsockopt s, SOL_SOCKET, SO_RCVBUF, opt, 4

    sa(0) = AF_INET
    sa(2) = port \ 256
    sa(3) = port Mod 256
    If ws_bind(s, sa(0), 16) <> 0 Then
        e = WSAGetLastError()
        If e = 10048 Or e = 10013 Then          ' 使用中 → 呼び出し側が次のポートを試す
            ws_closesocket s
            ReleaseWsa
            OpenUnicast = 0
            Exit Function
        End If
        CloseAndRaise s, "bind(" & port & ")"
    End If

    opt = 1
    If ws_ioctlsocket(s, FIONBIO, opt) <> 0 Then CloseAndRaise s, "ioctlsocket(FIONBIO)"
    OpenUnicast = s
End Function

' 送信。ip は "a.b.c.d"
Public Function SendTo(ByVal s As LongPtr, buf() As Byte, ByVal n As Long, _
                       ByVal ip As String, ByVal port As Long) As Boolean
    Dim sa(0 To 15) As Byte
    sa(0) = AF_INET
    sa(2) = port \ 256
    sa(3) = port Mod 256
    PutIp ip, sa, 4
    SendTo = (ws_sendto(s, buf(0), n, 0, sa(0), 16) = n)
End Function

' 以降のマルチキャスト送信に使うインターフェースを選ぶ
Public Function SetMulticastIf(ByVal s As LongPtr, ByVal ip As String) As Boolean
    Dim a(0 To 3) As Byte
    PutIp ip, a, 0
    SetMulticastIf = (ws_setsockopt(s, IPPROTO_IP, IP_MULTICAST_IF, a(0), 4) = 0)
End Function

' 1件受信する。戻り値 = バイト数 / RECV_NONE / RECV_SKIP / RECV_FAIL
Public Function RecvFrom(ByVal s As LongPtr, buf() As Byte, _
                         ByRef srcIp As String, ByRef srcPort As Long) As Long
    Dim from(0 To 15) As Byte, fromLen As Long, n As Long, e As Long
    fromLen = 16
    n = ws_recvfrom(s, buf(LBound(buf)), UBound(buf) - LBound(buf) + 1, 0, from(0), fromLen)
    If n >= 0 Then
        srcIp = from(4) & "." & from(5) & "." & from(6) & "." & from(7)
        srcPort = CLng(from(2)) * 256 + from(3)
        RecvFrom = n
        Exit Function
    End If
    ' VBA は Declare 呼び出しの直後に GetLastError を Err.LastDllError へ退避する。
    ' 後から WSAGetLastError を呼ぶと、その間に VBA 自身が値を書き換えていることがある
    e = Err.LastDllError
    If e = 0 Then e = WSAGetLastError()
    Select Case e
        Case WSAEWOULDBLOCK: RecvFrom = RECV_NONE
        Case WSAEMSGSIZE, WSAECONNRESET, WSAENETRESET: RecvFrom = RECV_SKIP
        Case Else
            mLastError = e
            RecvFrom = RECV_FAIL
    End Select
End Function

Public Sub CloseSocket(ByVal s As LongPtr)
    If s <> 0 And s <> -1 Then ws_closesocket s
    ReleaseWsa
End Sub

Public Function WsaErrText(ByVal e As Long) As String
    Select Case e
        Case 10013: WsaErrText = "アクセスが拒否されました"
        Case 10022: WsaErrText = "引数が不正です"
        Case 10048: WsaErrText = "ポートが使用中です"
        Case 10049: WsaErrText = "このPCにないアドレスです"
        Case 10050, 10051, 10065: WsaErrText = "ネットワークに届きません (未接続?)"
        Case Else: WsaErrText = "WSAエラー"
    End Select
End Function

Private Sub ReleaseWsa()
    If mStarted > 0 Then
        WSACleanup
        mStarted = mStarted - 1
    End If
End Sub

Private Sub CloseAndRaise(ByVal s As LongPtr, ByVal what As String)
    Dim e As Long
    e = WSAGetLastError()
    If s <> 0 And s <> -1 Then ws_closesocket s
    ReleaseWsa
    Err.Raise vbObjectError + 3, "RtpsNet", what & " 失敗 (" & e & ": " & WsaErrText(e) & ")"
End Sub

Private Sub PutIp(ByVal ip As String, b() As Byte, ByVal at As Long)
    Dim p() As String, k As Long, v As Long
    p = Split(ip, ".")
    If UBound(p) <> 3 Then Err.Raise vbObjectError + 2, "RtpsNet", "IPアドレスが不正です: " & ip
    For k = 0 To 3
        If Not IsNumeric(p(k)) Then Err.Raise vbObjectError + 2, "RtpsNet", "IPアドレスが不正です: " & ip
        v = CLng(p(k))
        If v < 0 Or v > 255 Then Err.Raise vbObjectError + 2, "RtpsNet", "IPアドレスが不正です: " & ip
        b(at + k) = v
    Next
End Sub
