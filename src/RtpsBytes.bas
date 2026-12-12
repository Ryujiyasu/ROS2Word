Attribute VB_Name = "RtpsBytes"
Option Explicit
'===========================================================
' RtpsBytes: バイト列を素手で読むための道具箱
'  - エンディアン指定つきの整数読み取り
'  - 16進表示、UTF-8 → VBA文字列 (kernel32 の MultiByteToWideChar)
'  - CDR 文字列 (uint32 長さ + 本体 + NUL)
'===========================================================

Private Declare PtrSafe Function MultiByteToWideChar Lib "kernel32" ( _
    ByVal CodePage As Long, ByVal dwFlags As Long, _
    ByVal lpMultiByteStr As LongPtr, ByVal cbMultiByte As Long, _
    ByVal lpWideCharStr As LongPtr, ByVal cchWideChar As Long) As Long

Private Declare PtrSafe Function WideCharToMultiByte Lib "kernel32" ( _
    ByVal CodePage As Long, ByVal dwFlags As Long, _
    ByVal lpWideCharStr As LongPtr, ByVal cchWideChar As Long, _
    ByVal lpMultiByteStr As LongPtr, ByVal cbMultiByte As Long, _
    ByVal lpDefaultChar As LongPtr, ByVal lpUsedDefaultChar As LongPtr) As Long

Private Declare PtrSafe Sub CopyMemory Lib "kernel32" Alias "RtlMoveMemory" ( _
    ByRef dst As Any, ByRef src As Any, ByVal n As LongPtr)

Private Const CP_UTF8 As Long = 65001

' 送信用の伸びるバイト列 (書き出しはすべてリトルエンディアン)
Public Type ByteBuf
    b() As Byte
    n As Long
End Type

'-----------------------------------------------------------
' 書き出し
'-----------------------------------------------------------
Public Sub BufInit(w As ByteBuf, Optional ByVal cap As Long = 512)
    ReDim w.b(0 To cap - 1)
    w.n = 0
End Sub

Private Sub BufGrow(w As ByteBuf, ByVal extra As Long)
    Dim cap As Long
    cap = UBound(w.b) + 1
    If w.n + extra <= cap Then Exit Sub
    Do While cap < w.n + extra
        cap = cap * 2
    Loop
    ReDim Preserve w.b(0 To cap - 1)
End Sub

Public Sub PutU8(w As ByteBuf, ByVal v As Long)
    BufGrow w, 1
    w.b(w.n) = v And &HFF&
    w.n = w.n + 1
End Sub

Public Sub PutU16LE(w As ByteBuf, ByVal v As Long)
    PutU8 w, v And &HFF&
    PutU8 w, (v \ &H100&) And &HFF&
End Sub

Public Sub PutU32LE(w As ByteBuf, ByVal v As Double)
    Dim k As Long, q As Double
    If v < 0 Then v = v + 4294967296#
    For k = 1 To 4
        q = Int(v / 256#)
        PutU8 w, CLng(v - q * 256#)
        v = q
    Next
End Sub

' float32 (IEEE 754, リトルエンディアン)。Single を CopyMemory で4バイトに写す
Public Sub PutF32LE(w As ByteBuf, ByVal v As Double)
    Dim s As Single, t(0 To 3) As Byte
    s = CSng(v)
    CopyMemory t(0), s, 4
    PutRaw w, t, 0, 4
End Sub

' SequenceNumber_t = high(int32) + low(uint32)
Public Sub PutSN(w As ByteBuf, ByVal sn As Double)
    Dim hi As Double
    hi = Int(sn / 4294967296#)
    PutU32LE w, hi
    PutU32LE w, sn - hi * 4294967296#
End Sub

' "45.58.43" のような16進文字列をそのままバイトで書く
Public Sub PutHex(w As ByteBuf, ByVal hexs As String)
    Dim k As Long
    hexs = Replace(Replace(hexs, ".", ""), " ", "")
    For k = 1 To Len(hexs) - 1 Step 2
        PutU8 w, CLng("&H" & Mid$(hexs, k, 2))
    Next
End Sub

Public Sub PutRaw(w As ByteBuf, src() As Byte, ByVal i As Long, ByVal n As Long)
    Dim k As Long
    If n <= 0 Then Exit Sub
    BufGrow w, n
    For k = 0 To n - 1
        w.b(w.n + k) = src(i + k)
    Next
    w.n = w.n + n
End Sub

' CDR 文字列: uint32 長さ(NUL込み) + UTF-8 + NUL
Public Sub PutCdrString(w As ByteBuf, ByVal s As String)
    Dim u() As Byte, n As Long
    n = StrToUtf8(s, u)
    PutU32LE w, n + 1
    If n > 0 Then PutRaw w, u, 0, n
    PutU8 w, 0
End Sub

' base から数えて4バイト境界まで 0 で埋める
Public Sub Pad4(w As ByteBuf, ByVal base As Long)
    Do While ((w.n - base) Mod 4) <> 0
        PutU8 w, 0
    Loop
End Sub

Public Sub PatchU16LE(w As ByteBuf, ByVal at As Long, ByVal v As Long)
    w.b(at) = v And &HFF&
    w.b(at + 1) = (v \ &H100&) And &HFF&
End Sub

' 文字列 → UTF-8 (戻り値 = バイト数)
Public Function StrToUtf8(ByVal s As String, u() As Byte) As Long
    Dim n As Long
    If Len(s) = 0 Then Exit Function
    n = WideCharToMultiByte(CP_UTF8, 0, StrPtr(s), Len(s), 0, 0, 0, 0)
    If n <= 0 Then Exit Function
    ReDim u(0 To n - 1)
    WideCharToMultiByte CP_UTF8, 0, StrPtr(s), Len(s), VarPtr(u(0)), n, 0, 0
    StrToUtf8 = n
End Function

'-----------------------------------------------------------
' 読み取り
'-----------------------------------------------------------

' 符号なし16bit
Public Function U16(b() As Byte, ByVal i As Long, ByVal le As Boolean) As Long
    If le Then
        U16 = CLng(b(i)) + CLng(b(i + 1)) * &H100&
    Else
        U16 = CLng(b(i)) * &H100& + CLng(b(i + 1))
    End If
End Function

' 符号なし32bit (VBA の Long は符号付きなので Double で受ける)
Public Function U32(b() As Byte, ByVal i As Long, ByVal le As Boolean) As Double
    If le Then
        U32 = b(i) + b(i + 1) * 256# + b(i + 2) * 65536# + b(i + 3) * 16777216#
    Else
        U32 = b(i + 3) + b(i + 2) * 256# + b(i + 1) * 65536# + b(i) * 16777216#
    End If
End Function

' float64 (IEEE 754)。ビッグエンディアンならバイトを逆順に並べてから CopyMemory で Double に流し込む
Public Function F64(b() As Byte, ByVal i As Long, ByVal le As Boolean) As Double
    Dim t(0 To 7) As Byte, k As Long, d As Double
    For k = 0 To 7
        If le Then t(k) = b(i + k) Else t(k) = b(i + 7 - k)
    Next
    CopyMemory d, t(0), 8
    F64 = d
End Function

' SequenceNumber_t (high int32 + low uint32) → Double
Public Function SN64(b() As Byte, ByVal i As Long, ByVal le As Boolean) As Double
    SN64 = I32(b, i, le) * 4294967296# + U32(b, i + 4, le)
End Function

' 符号付き32bit
Public Function I32(b() As Byte, ByVal i As Long, ByVal le As Boolean) As Long
    Dim v As Double
    v = U32(b, i, le)
    If v >= 2147483648# Then v = v - 4294967296#
    I32 = CLng(v)
End Function

' 16進表示 (例: 01.0f.ab)
Public Function HexBytes(b() As Byte, ByVal i As Long, ByVal n As Long, _
                         Optional ByVal sep As String = "") As String
    Dim k As Long, s As String
    For k = 0 To n - 1
        If k > 0 Then s = s & sep
        s = s & LCase$(Right$("0" & Hex$(b(i + k)), 2))
    Next
    HexBytes = s
End Function

' UTF-8 のバイト列 → 文字列
Public Function Utf8ToStr(b() As Byte, ByVal i As Long, ByVal n As Long) As String
    Dim cch As Long, s As String
    If n <= 0 Then Exit Function
    cch = MultiByteToWideChar(CP_UTF8, 0, VarPtr(b(i)), n, 0, 0)
    If cch <= 0 Then Exit Function
    s = String$(cch, vbNullChar)
    MultiByteToWideChar CP_UTF8, 0, VarPtr(b(i)), n, StrPtr(s), cch
    Utf8ToStr = s
End Function

' 表示できるなら文字列、制御文字が混じるなら16進で返す
Public Function SafeText(b() As Byte, ByVal i As Long, ByVal n As Long) As String
    Dim k As Long
    Do While n > 0
        If b(i + n - 1) <> 0 Then Exit Do
        n = n - 1                       ' 末尾の NUL は捨てる
    Loop
    If n <= 0 Then Exit Function
    For k = i To i + n - 1
        If b(k) < &H20 Or b(k) = &H7F Then
            SafeText = "0x" & HexBytes(b, i, n)
            Exit Function
        End If
    Next
    SafeText = Utf8ToStr(b, i, n)
End Function

' CDR 文字列: uint32 長さ(終端NUL込み) + 本体。pos は読み終わった位置へ進む
Public Function CdrString(b() As Byte, ByRef pos As Long, ByVal le As Boolean, _
                          ByVal limit As Long) As String
    Dim n As Double
    If pos + 4 > limit Then pos = limit: Exit Function
    n = U32(b, pos, le)
    pos = pos + 4
    If n > limit - pos Then pos = limit: Exit Function
    CdrString = SafeText(b, pos, CLng(n))
    pos = pos + CLng(n)
End Function

' base から数えて a バイト境界に揃える
Public Function AlignPos(ByVal pos As Long, ByVal base As Long, ByVal a As Long) As Long
    AlignPos = base + ((pos - base + a - 1) \ a) * a
End Function
