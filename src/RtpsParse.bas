Attribute VB_Name = "RtpsParse"
Option Explicit
'===========================================================
' RtpsParse: RTPS メッセージの解剖 (OMG DDSI-RTPS 2.x)
'
'  メッセージ = ヘッダ(20) + サブメッセージ列
'    ヘッダ    = "RTPS" + version(2) + vendorId(2) + guidPrefix(12)
'    サブメッセージ = id(1) + flags(1) + octetsToNextHeader(2) + 本体
'                     flags の bit0 (E) が 1 ならリトルエンディアン
'
'  ParseMessage を呼ぶと、次の3つが取り出せる
'    - SPDP (参加者の告知)          SpdpCount / SpdpAt
'    - SEDP (エンドポイントの告知)  SedpCount / SedpAt
'    - 再送制御などのイベント       EventCount / EventAt
'===========================================================

' --- サブメッセージ ID ---
Public Const SM_PAD As Long = &H1
Public Const SM_ACKNACK As Long = &H6
Public Const SM_HEARTBEAT As Long = &H7
Public Const SM_GAP As Long = &H8
Public Const SM_INFO_TS As Long = &H9
Public Const SM_INFO_SRC As Long = &HC
Public Const SM_INFO_REPLY_IP4 As Long = &HD
Public Const SM_INFO_DST As Long = &HE
Public Const SM_INFO_REPLY As Long = &HF
Public Const SM_NACK_FRAG As Long = &H12
Public Const SM_HEARTBEAT_FRAG As Long = &H13
Public Const SM_DATA As Long = &H15
Public Const SM_DATA_FRAG As Long = &H16

' --- DATA のフラグ ---
Private Const DATA_Q As Long = &H2      ' インラインQoSあり
Private Const DATA_D As Long = &H4      ' データあり
Private Const DATA_K As Long = &H8      ' キーのみ

' --- パラメータ ID ---
Public Const PID_SENTINEL As Long = &H1
Public Const PID_PARTICIPANT_LEASE_DURATION As Long = &H2
Public Const PID_TOPIC_NAME As Long = &H5
Public Const PID_TYPE_NAME As Long = &H7
Public Const PID_DOMAIN_ID As Long = &HF
Public Const PID_PROTOCOL_VERSION As Long = &H15
Public Const PID_VENDORID As Long = &H16
Public Const PID_RELIABILITY As Long = &H1A
Public Const PID_DURABILITY As Long = &H1D
Public Const PID_USER_DATA As Long = &H2C
Public Const PID_UNICAST_LOCATOR As Long = &H2F
Public Const PID_DEFAULT_UNICAST_LOCATOR As Long = &H31
Public Const PID_METATRAFFIC_UNICAST_LOCATOR As Long = &H32
Public Const PID_METATRAFFIC_MULTICAST_LOCATOR As Long = &H33
Public Const PID_DEFAULT_MULTICAST_LOCATOR As Long = &H48
Public Const PID_PARTICIPANT_GUID As Long = &H50
Public Const PID_BUILTIN_ENDPOINT_SET As Long = &H58
Public Const PID_PROPERTY_LIST As Long = &H59
Public Const PID_ENDPOINT_GUID As Long = &H5A
Public Const PID_ENTITY_NAME As Long = &H62
Public Const PID_KEY_HASH As Long = &H70
Public Const PID_STATUS_INFO As Long = &H71

' --- 組み込みエンティティ ID ---
Public Const EID_PARTICIPANT As String = "000001c1"
Public Const EID_SPDP_W As String = "000100c2"
Public Const EID_SPDP_R As String = "000100c7"
Public Const EID_PUB_W As String = "000003c2"     ' SEDP publications announcer
Public Const EID_PUB_R As String = "000003c7"
Public Const EID_SUB_W As String = "000004c2"     ' SEDP subscriptions announcer
Public Const EID_SUB_R As String = "000004c7"

' --- イベントの種類 ---
Public Const EV_DATA As Long = 1
Public Const EV_HB As Long = 2
Public Const EV_ACKNACK As Long = 3
Public Const EV_GAP As Long = 4

Public Type RtpsMessage
    Valid As Boolean
    Proto As String         ' "2.3" など
    VendorId As String      ' "01.0f" など
    Vendor As String        ' "eProsima Fast DDS" など
    Prefix As String        ' 送信元の GUID プレフィックス (12バイト)
    Summary As String       ' サブメッセージの並び
End Type

Public Type SpdpInfo
    Prefix As String
    Disposed As Boolean     ' 退出の通知 (status_info の disposed/unregistered)
    Proto As String
    DomainId As String
    LeaseSec As Double      ' -1 = 無限
    UserData As String      ' ROS 2 なら "enclave=/;"
    EntityName As String
    Props As String         ' Fast DDS ならホスト名・ユーザー名・プロセスID
    MetaUni As String
    MetaMulti As String
    DefUni As String
    DefMulti As String
End Type

Public Type SedpInfo
    IsPub As Boolean        ' True = 発行 (DataWriter), False = 購読 (DataReader)
    Disposed As Boolean
    EndpointGuid As String  ' 16バイト
    ParticipantPrefix As String
    Topic As String
    TypeName As String
    Reliability As String
    Durability As String
    UniLocs As String       ' エンドポイント個別のユニキャスト宛先 (無ければ参加者の既定を使う)
    TypeHash As String      ' USER_DATA の "typehash=RIHS01_...;" (ROS 2 Iron 以降)
End Type

Public Type RtpsEvent
    Kind As Long
    DstPrefix As String     ' INFO_DST の宛先 ("" = 全員宛て)
    ReaderId As String
    WriterId As String
    SN As Double            ' DATA の番号
    First As Double         ' HB: firstSN / ACKNACK: bitmapBase / GAP: gapStart
    Last As Double          ' HB: lastSN / GAP: gapList の bitmapBase
    NumBits As Long         ' ACKNACK / GAP のビットマップ長
    Bits(0 To 7) As Long    ' ビットマップ (先頭ビット = 各ワードの最上位ビット)
    Final As Boolean
    SedpIndex As Long       ' SEDP の DATA なら SedpAt の番号
    PayloadAt As Long       ' DATA の serializedPayload の位置と長さ
    PayloadLen As Long
End Type

Private mSpdp() As SpdpInfo
Private mSpdpCount As Long
Private mSedp() As SedpInfo
Private mSedpCount As Long
Private mEv() As RtpsEvent
Private mEvCount As Long

Public Function SpdpCount() As Long
    SpdpCount = mSpdpCount
End Function

Public Function SpdpAt(ByVal i As Long) As SpdpInfo
    SpdpAt = mSpdp(i)
End Function

Public Function SedpCount() As Long
    SedpCount = mSedpCount
End Function

Public Function SedpAt(ByVal i As Long) As SedpInfo
    SedpAt = mSedp(i)
End Function

Public Function EventCount() As Long
    EventCount = mEvCount
End Function

Public Function EventAt(ByVal i As Long) As RtpsEvent
    EventAt = mEv(i)
End Function

Public Function ParseMessage(b() As Byte, ByVal n As Long) As RtpsMessage
    Dim m As RtpsMessage
    Dim pos As Long, body As Long, bodyEnd As Long
    Dim sid As Long, fl As Long, le As Boolean, oth As Long
    Dim s As String, dst As String

    mSpdpCount = 0
    mSedpCount = 0
    mEvCount = 0
    If n < 20 Then GoTo Done
    If b(0) <> 82 Or b(1) <> 84 Or b(2) <> 80 Or b(3) <> 83 Then GoTo Done   ' "RTPS"

    m.Valid = True
    m.Proto = b(4) & "." & b(5)
    m.VendorId = HexBytes(b, 6, 2, ".")
    m.Vendor = VendorName(b(6), b(7))
    m.Prefix = HexBytes(b, 8, 12, ".")

    pos = 20
    Do While pos + 4 <= n
        sid = b(pos)
        fl = b(pos + 1)
        le = ((fl And 1) <> 0)
        oth = U16(b, pos + 2, le)
        body = pos + 4
        ' octetsToNextHeader = 0 は「最後まで」(PAD と INFO_TS を除く)
        If oth = 0 And sid <> SM_PAD And sid <> SM_INFO_TS Then
            bodyEnd = n
        Else
            bodyEnd = body + oth
        End If
        If bodyEnd > n Then
            s = s & " [途中で切れている]"
            Exit Do
        End If
        If sid = SM_INFO_DST And body + 12 <= bodyEnd Then
            dst = HexBytes(b, body, 12, ".")
            If dst = "00.00.00.00.00.00.00.00.00.00.00.00" Then dst = ""
        End If
        s = s & " " & SubmsgLabel(b, sid, fl, le, body, bodyEnd, m.Prefix, dst)
        pos = bodyEnd
    Loop
    m.Summary = Trim$(s)
Done:
    ParseMessage = m
End Function

Private Function SubmsgLabel(b() As Byte, ByVal sid As Long, ByVal fl As Long, ByVal le As Boolean, _
                             ByVal body As Long, ByVal bodyEnd As Long, _
                             ByVal hdrPrefix As String, ByVal dst As String) As String
    Dim nm As String, ev As RtpsEvent
    nm = SubmsgName(sid)
    ev.DstPrefix = dst
    ev.Final = ((fl And 2) <> 0)
    Select Case sid
        Case SM_DATA
            nm = nm & "(" & HandleData(b, fl, le, body, bodyEnd, hdrPrefix, dst) & ")"
        Case SM_DATA_FRAG
            If body + 12 <= bodyEnd Then nm = nm & "(" & EntityLabel(HexBytes(b, body + 8, 4)) & ")"
        Case SM_HEARTBEAT
            ' readerId(4) writerId(4) firstSN(8) lastSN(8) count(4)
            If body + 28 <= bodyEnd Then
                ev.Kind = EV_HB
                ev.ReaderId = HexBytes(b, body, 4)
                ev.WriterId = HexBytes(b, body + 4, 4)
                ev.First = SN64(b, body + 8, le)
                ev.Last = SN64(b, body + 16, le)
                PushEvent ev
                nm = nm & "(" & EntityLabel(ev.WriterId) & " " & ev.First & "-" & ev.Last & ")"
            End If
        Case SM_ACKNACK
            ' readerId(4) writerId(4) SequenceNumberSet count(4)
            If body + 20 <= bodyEnd Then
                ev.Kind = EV_ACKNACK
                ev.ReaderId = HexBytes(b, body, 4)
                ev.WriterId = HexBytes(b, body + 4, 4)
                ReadSnSet b, body + 8, bodyEnd, le, ev.First, ev
                PushEvent ev
                nm = nm & "(" & EntityLabel(ev.WriterId) & " " & ev.First & "+" & ev.NumBits & ")"
            End If
        Case SM_GAP
            ' readerId(4) writerId(4) gapStart(8) gapList(SequenceNumberSet)
            If body + 28 <= bodyEnd Then
                ev.Kind = EV_GAP
                ev.ReaderId = HexBytes(b, body, 4)
                ev.WriterId = HexBytes(b, body + 4, 4)
                ev.First = SN64(b, body + 8, le)
                ReadSnSet b, body + 16, bodyEnd, le, ev.Last, ev
                PushEvent ev
                nm = nm & "(" & EntityLabel(ev.WriterId) & ")"
            End If
        Case SM_HEARTBEAT_FRAG
            If body + 8 <= bodyEnd Then nm = nm & "(" & EntityLabel(HexBytes(b, body + 4, 4)) & ")"
        Case SM_NACK_FRAG
            If body + 8 <= bodyEnd Then nm = nm & "(" & EntityLabel(HexBytes(b, body, 4)) & ")"
    End Select
    SubmsgLabel = nm
End Function

' SequenceNumberSet = bitmapBase(8) + numBits(4) + bitmap(4 x ceil(numBits/32))
Private Sub ReadSnSet(b() As Byte, ByVal p As Long, ByVal lim As Long, ByVal le As Boolean, _
                      ByRef base As Double, ev As RtpsEvent)
    Dim k As Long, words As Long
    If p + 12 > lim Then Exit Sub
    base = SN64(b, p, le)
    ev.NumBits = CLng(U32(b, p + 8, le))
    If ev.NumBits > 256 Then ev.NumBits = 256
    words = (ev.NumBits + 31) \ 32
    For k = 0 To words - 1
        If p + 12 + k * 4 + 4 <= lim Then ev.Bits(k) = I32(b, p + 12 + k * 4, le)
    Next
End Sub

' ビットマップの i 番目 (0 始まり) が立っているか
Public Function SnBit(ev As RtpsEvent, ByVal i As Long) As Boolean
    Dim w As Long, sh As Long, mask As Long
    w = ev.Bits(i \ 32)
    sh = 31 - (i Mod 32)
    If sh = 31 Then
        mask = &H80000000
    Else
        mask = 2 ^ sh
    End If
    SnBit = ((w And mask) <> 0)
End Function

' DATA サブメッセージ:
'   extraFlags(2) octetsToInlineQos(2) readerId(4) writerId(4) writerSN(8)
'   [inlineQos] [serializedPayload]
Private Function HandleData(b() As Byte, ByVal fl As Long, ByVal le As Boolean, _
                            ByVal body As Long, ByVal bodyEnd As Long, _
                            ByVal hdrPrefix As String, ByVal dst As String) As String
    Dim otiq As Long, wid As String, p As Long
    Dim statusFlags As Long, keyHash As String
    Dim info As SpdpInfo, ep As SedpInfo, ev As RtpsEvent

    If body + 20 > bodyEnd Then HandleData = "?": Exit Function
    otiq = U16(b, body + 2, le)
    wid = HexBytes(b, body + 8, 4)
    HandleData = EntityLabel(wid)

    p = body + 4 + otiq
    If p > bodyEnd Then Exit Function
    If (fl And DATA_Q) <> 0 Then ParseInlineQos b, p, bodyEnd, le, statusFlags, keyHash

    ev.Kind = EV_DATA
    ev.DstPrefix = dst
    ev.ReaderId = HexBytes(b, body + 4, 4)
    ev.WriterId = wid
    ev.SN = SN64(b, body + 12, le)
    If (fl And (DATA_D Or DATA_K)) <> 0 Then
        ev.PayloadAt = p
        ev.PayloadLen = bodyEnd - p
    End If

    Select Case wid
        Case EID_SPDP_W
            info.Prefix = hdrPrefix
            If Len(keyHash) > 0 Then info.Prefix = Left$(keyHash, 35)
            info.Disposed = ((statusFlags And 3) <> 0)
            If ev.PayloadLen > 0 Then ParseSpdpPayload b, p, bodyEnd, info
            If info.Disposed Then HandleData = HandleData & ":退出"
            PushSpdp info
        Case EID_PUB_W, EID_SUB_W
            ep.IsPub = (wid = EID_PUB_W)
            ep.EndpointGuid = keyHash
            ep.Disposed = ((statusFlags And 3) <> 0)
            If ev.PayloadLen > 0 Then ParseSedpPayload b, p, bodyEnd, ep
            If Len(ep.ParticipantPrefix) = 0 And Len(ep.EndpointGuid) > 0 Then
                ep.ParticipantPrefix = Left$(ep.EndpointGuid, 35)
            End If
            If ep.Disposed Then
                HandleData = HandleData & ":退出"
            ElseIf Len(ep.Topic) > 0 Then
                HandleData = HandleData & ":" & ep.Topic
            End If
            If Len(ep.EndpointGuid) > 0 Then
                PushSedp ep
                ev.SedpIndex = mSedpCount
            End If
    End Select
    PushEvent ev
End Function

' インラインQoS はサブメッセージと同じエンディアン
Private Sub ParseInlineQos(b() As Byte, ByRef p As Long, ByVal lim As Long, ByVal le As Boolean, _
                           ByRef statusFlags As Long, ByRef keyHash As String)
    Dim pid As Long, plen As Long
    Do While p + 4 <= lim
        pid = U16(b, p, le)
        plen = U16(b, p + 2, le)
        p = p + 4
        If pid = PID_SENTINEL Then Exit Do
        If p + plen > lim Then p = lim: Exit Do
        Select Case pid
            Case PID_KEY_HASH
                If plen >= 16 Then keyHash = HexBytes(b, p, 16, ".")
            Case PID_STATUS_INFO
                If plen >= 4 Then statusFlags = b(p + 3)
        End Select
        p = p + plen
    Loop
End Sub

' 本体のエンカプセレーション: 0x0002 = PL_CDR_BE, 0x0003 = PL_CDR_LE
Private Function PayloadLE(b() As Byte, ByVal p As Long, ByRef ok As Boolean) As Boolean
    Select Case CLng(b(p)) * 256 + b(p + 1)
        Case 2: PayloadLE = False: ok = True
        Case 3: PayloadLE = True: ok = True
        Case Else: ok = False
    End Select
End Function

Private Sub ParseSpdpPayload(b() As Byte, ByVal p As Long, ByVal lim As Long, info As SpdpInfo)
    Dim le As Boolean, ok As Boolean, q As Long, v As Long
    Dim pid As Long, plen As Long, pos As Long, n As Double

    If p + 4 > lim Then Exit Sub
    le = PayloadLE(b, p, ok)
    If Not ok Then Exit Sub
    If Not info.Disposed Then info.LeaseSec = 100       ' 仕様上の既定値

    q = p + 4
    Do While q + 4 <= lim
        pid = U16(b, q, le)
        plen = U16(b, q + 2, le)
        v = q + 4
        If pid = PID_SENTINEL Then Exit Do
        If v + plen > lim Then Exit Do
        If (pid And &H8000&) = 0 Then               ' ベンダー独自の PID は読まない
            Select Case pid And &H3FFF&
                Case PID_PROTOCOL_VERSION
                    If plen >= 2 Then info.Proto = b(v) & "." & b(v + 1)
                Case PID_DOMAIN_ID
                    If plen >= 4 Then info.DomainId = CStr(U32(b, v, le))
                Case PID_PARTICIPANT_GUID
                    If plen >= 12 Then info.Prefix = HexBytes(b, v, 12, ".")
                Case PID_PARTICIPANT_LEASE_DURATION
                    If plen >= 8 Then info.LeaseSec = DurationSec(b, v, le)
                Case PID_METATRAFFIC_UNICAST_LOCATOR
                    If plen >= 24 Then AddTo info.MetaUni, FormatLocator(b, v, le)
                Case PID_METATRAFFIC_MULTICAST_LOCATOR
                    If plen >= 24 Then AddTo info.MetaMulti, FormatLocator(b, v, le)
                Case PID_DEFAULT_UNICAST_LOCATOR
                    If plen >= 24 Then AddTo info.DefUni, FormatLocator(b, v, le)
                Case PID_DEFAULT_MULTICAST_LOCATOR
                    If plen >= 24 Then AddTo info.DefMulti, FormatLocator(b, v, le)
                Case PID_USER_DATA
                    If plen >= 4 Then
                        n = U32(b, v, le)
                        If n <= plen - 4 Then info.UserData = SafeText(b, v + 4, CLng(n))
                    End If
                Case PID_ENTITY_NAME
                    pos = v
                    info.EntityName = CdrString(b, pos, le, v + plen)
                Case PID_PROPERTY_LIST
                    info.Props = ParseProps(b, v, v + plen, le)
            End Select
        End If
        q = v + plen
    Loop
End Sub

' "key1=value1;key2=value2;" から key の値を取り出す
Private Function UserDataValue(ByVal s As String, ByVal key As String) As String
    Dim parts() As String, k As Long
    parts = Split(s, ";")
    For k = 0 To UBound(parts)
        If Left$(parts(k), Len(key) + 1) = key & "=" Then
            UserDataValue = Mid$(parts(k), Len(key) + 2)
            Exit Function
        End If
    Next
End Function

Private Sub ParseSedpPayload(b() As Byte, ByVal p As Long, ByVal lim As Long, ep As SedpInfo)
    Dim le As Boolean, ok As Boolean, q As Long, v As Long
    Dim pid As Long, plen As Long, pos As Long, n As Double

    If p + 4 > lim Then Exit Sub
    le = PayloadLE(b, p, ok)
    If Not ok Then Exit Sub
    ' QoS の既定値 (DDS 仕様): 書き手は RELIABLE、読み手は BEST_EFFORT、耐久性は VOLATILE
    If Not ep.Disposed Then
        If ep.IsPub Then ep.Reliability = "RELIABLE" Else ep.Reliability = "BEST_EFFORT"
        ep.Durability = "VOLATILE"
    End If

    q = p + 4
    Do While q + 4 <= lim
        pid = U16(b, q, le)
        plen = U16(b, q + 2, le)
        v = q + 4
        If pid = PID_SENTINEL Then Exit Do
        If v + plen > lim Then Exit Do
        If (pid And &H8000&) = 0 Then
            Select Case pid And &H3FFF&
                Case PID_ENDPOINT_GUID
                    If plen >= 16 Then ep.EndpointGuid = HexBytes(b, v, 16, ".")
                Case PID_PARTICIPANT_GUID
                    If plen >= 12 Then ep.ParticipantPrefix = HexBytes(b, v, 12, ".")
                Case PID_UNICAST_LOCATOR
                    If plen >= 24 Then AddTo ep.UniLocs, FormatLocator(b, v, le)
                Case PID_USER_DATA
                    If plen >= 4 Then
                        n = U32(b, v, le)
                        If n <= plen - 4 Then ep.TypeHash = UserDataValue(SafeText(b, v + 4, CLng(n)), "typehash")
                    End If
                Case PID_TOPIC_NAME
                    pos = v
                    ep.Topic = CdrString(b, pos, le, v + plen)
                Case PID_TYPE_NAME
                    pos = v
                    ep.TypeName = CdrString(b, pos, le, v + plen)
                Case PID_RELIABILITY
                    If plen >= 4 Then
                        Select Case U32(b, v, le)
                            Case 1: ep.Reliability = "BEST_EFFORT"
                            Case 2, 3: ep.Reliability = "RELIABLE"
                            Case Else: ep.Reliability = "?" & U32(b, v, le)
                        End Select
                    End If
                Case PID_DURABILITY
                    If plen >= 4 Then
                        Select Case U32(b, v, le)
                            Case 0: ep.Durability = "VOLATILE"
                            Case 1: ep.Durability = "TRANSIENT_LOCAL"
                            Case 2: ep.Durability = "TRANSIENT"
                            Case 3: ep.Durability = "PERSISTENT"
                        End Select
                    End If
            End Select
        End If
        q = v + plen
    Loop
End Sub

' Duration_t = 秒(int32) + 端数(uint32, 1/2^32 秒)
Private Function DurationSec(b() As Byte, ByVal v As Long, ByVal le As Boolean) As Double
    Dim sec As Long
    sec = I32(b, v, le)
    If sec = &H7FFFFFFF Then
        DurationSec = -1
    Else
        DurationSec = sec + U32(b, v + 4, le) / 4294967296#
    End If
End Function

' Locator_t = kind(int32) + port(uint32) + address(16)
Private Function FormatLocator(b() As Byte, ByVal v As Long, ByVal le As Boolean) As String
    Dim kind As Long, port As String, k As Long, s As String
    kind = I32(b, v, le)
    port = CStr(U32(b, v + 4, le))
    Select Case kind
        Case 1      ' UDPv4: アドレスは末尾4バイト
            FormatLocator = b(v + 20) & "." & b(v + 21) & "." & b(v + 22) & "." & b(v + 23) & ":" & port
        Case 2      ' UDPv6
            For k = 0 To 7
                If k > 0 Then s = s & ":"
                s = s & HexBytes(b, v + 8 + k * 2, 2)
            Next
            FormatLocator = "[" & s & "]:" & port
        Case 16777216   ' Fast DDS の共有メモリ (LOCATOR_KIND_SHM)
            FormatLocator = "SHM:" & port
        Case Else
            FormatLocator = "kind" & kind & ":" & port
    End Select
End Function

' PropertySeq = 件数(uint32) + (名前 CDR文字列 + 値 CDR文字列) x 件数
Private Function ParseProps(b() As Byte, ByVal v As Long, ByVal lim As Long, ByVal le As Boolean) As String
    Dim cnt As Double, k As Long, pos As Long, nm As String, vl As String, s As String
    If v + 4 > lim Then Exit Function
    cnt = U32(b, v, le)
    If cnt > 64 Then cnt = 64
    pos = v + 4
    For k = 1 To CLng(cnt)
        pos = AlignPos(pos, v, 4)
        If pos + 4 > lim Then Exit For
        nm = CdrString(b, pos, le, lim)
        pos = AlignPos(pos, v, 4)
        If pos + 4 > lim Then Exit For
        vl = CdrString(b, pos, le, lim)
        AddTo s, Replace(nm, "fastdds.physical_data.", "") & "=" & vl, "; "
    Next
    ParseProps = s
End Function

Private Sub AddTo(ByRef s As String, ByVal x As String, Optional ByVal sep As String = ", ")
    If Len(x) = 0 Then Exit Sub
    If Len(s) > 0 Then s = s & sep
    s = s & x
End Sub

Private Sub PushSpdp(info As SpdpInfo)
    mSpdpCount = mSpdpCount + 1
    If mSpdpCount = 1 Then
        ReDim mSpdp(1 To 4)
    ElseIf mSpdpCount > UBound(mSpdp) Then
        ReDim Preserve mSpdp(1 To mSpdpCount * 2)
    End If
    mSpdp(mSpdpCount) = info
End Sub

Private Sub PushSedp(ep As SedpInfo)
    mSedpCount = mSedpCount + 1
    If mSedpCount = 1 Then
        ReDim mSedp(1 To 8)
    ElseIf mSedpCount > UBound(mSedp) Then
        ReDim Preserve mSedp(1 To mSedpCount * 2)
    End If
    mSedp(mSedpCount) = ep
End Sub

Private Sub PushEvent(ev As RtpsEvent)
    mEvCount = mEvCount + 1
    If mEvCount = 1 Then
        ReDim mEv(1 To 8)
    ElseIf mEvCount > UBound(mEv) Then
        ReDim Preserve mEv(1 To mEvCount * 2)
    End If
    mEv(mEvCount) = ev
End Sub

Public Function SubmsgName(ByVal sid As Long) As String
    Select Case sid
        Case SM_PAD: SubmsgName = "PAD"
        Case SM_ACKNACK: SubmsgName = "ACKNACK"
        Case SM_HEARTBEAT: SubmsgName = "HEARTBEAT"
        Case SM_GAP: SubmsgName = "GAP"
        Case SM_INFO_TS: SubmsgName = "INFO_TS"
        Case SM_INFO_SRC: SubmsgName = "INFO_SRC"
        Case SM_INFO_REPLY_IP4: SubmsgName = "INFO_REPLY_IP4"
        Case SM_INFO_DST: SubmsgName = "INFO_DST"
        Case SM_INFO_REPLY: SubmsgName = "INFO_REPLY"
        Case SM_NACK_FRAG: SubmsgName = "NACK_FRAG"
        Case SM_HEARTBEAT_FRAG: SubmsgName = "HEARTBEAT_FRAG"
        Case SM_DATA: SubmsgName = "DATA"
        Case SM_DATA_FRAG: SubmsgName = "DATA_FRAG"
        Case Else: SubmsgName = "0x" & LCase$(Right$("0" & Hex$(sid), 2))
    End Select
End Function

' エンティティID → 役割
Public Function EntityLabel(ByVal eid As String) As String
    Select Case eid
        Case "00000000": EntityLabel = "*"
        Case EID_SPDP_W: EntityLabel = "SPDP"
        Case EID_SPDP_R: EntityLabel = "SPDP-R"
        Case EID_PUB_W: EntityLabel = "SEDP-pub"
        Case EID_PUB_R: EntityLabel = "SEDP-pub-R"
        Case EID_SUB_W: EntityLabel = "SEDP-sub"
        Case EID_SUB_R: EntityLabel = "SEDP-sub-R"
        Case "000200c2": EntityLabel = "PMD"
        Case "000200c7": EntityLabel = "PMD-R"
        Case Else
            If Left$(Right$(eid, 2), 1) = "c" Then
                EntityLabel = "builtin:" & eid
            Else
                EntityLabel = "user:" & eid
            End If
    End Select
End Function

' ROS 2 のトピック名の決まり: rt/ = トピック, rq/ rr/ = サービスの要求と応答
Public Function RosName(ByVal topic As String) As String
    Select Case Left$(topic, 3)
        Case "rt/": RosName = Mid$(topic, 3)
        Case "rq/": RosName = Mid$(topic, 3) & " (サービス要求)"
        Case "rr/": RosName = Mid$(topic, 3) & " (サービス応答)"
        Case Else: RosName = ""
    End Select
End Function

' OMG 登録のベンダーID
Public Function VendorName(ByVal hi As Long, ByVal lo As Long) As String
    If hi = 1 Then
        Select Case lo
            Case &H1: VendorName = "RTI Connext DDS"
            Case &H2: VendorName = "ADLINK OpenSplice"
            Case &H3: VendorName = "OCI OpenDDS"
            Case &H4: VendorName = "MilSoft"
            Case &H5: VendorName = "Kongsberg InterCOM"
            Case &H6: VendorName = "TwinOaks CoreDX"
            Case &H7: VendorName = "Lakota Technical"
            Case &H8: VendorName = "ICOUP Consulting"
            Case &H9: VendorName = "ETRI Diamond DDS"
            Case &HA: VendorName = "RTI Connext Micro"
            Case &HB: VendorName = "ADLINK Vortex Cafe"
            Case &HC: VendorName = "PrismTech"
            Case &HD: VendorName = "ADLINK Vortex Lite"
            Case &HE: VendorName = "Technicolor Qeo"
            Case &HF: VendorName = "eProsima Fast DDS"
            Case &H10: VendorName = "Eclipse Cyclone DDS"
            Case &H11: VendorName = "GurumNetworks GurumDDS"
            Case &H12: VendorName = "Atostek RustDDS"
            Case &H13: VendorName = "Nanjing Zhenrong ZRDDS"
            Case &H14: VendorName = "S2E Dust DDS"
        End Select
    End If
    If Len(VendorName) = 0 Then
        VendorName = "不明 (" & LCase$(Right$("0" & Hex$(hi), 2) & "." & Right$("0" & Hex$(lo), 2)) & ")"
    End If
End Function
