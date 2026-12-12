Attribute VB_Name = "Sha256"
Option Explicit
'===========================================================
' Sha256: SHA-256 (FIPS 180-4) を VBA だけで計算する (Lv6)
'
'  Windows には CryptoAPI / CNG があるが、あえて使わない。
'  VBA には符号なし 32 ビット整数もシフト演算子もないので、
'  64 ビット版 Office の LongLong に 32 ビット値を入れ、
'    足し算    → 足してから And &HFFFFFFFF
'    右シフト  → 2 の累乗で割る (\)
'    右回転    → 右シフト Or (左シフトして 32 ビットに切る)
'  で済ませる。LongLong は 63 ビットまで正なので、32 ビット値を
'  2^31 倍までしても溢れない。
'===========================================================

Private mReady As Boolean
Private M32 As LongLong                  ' 2^32 - 1
Private P2(0 To 32) As LongLong          ' 2^n
Private K(0 To 63) As LongLong

Private Sub Init()
    Dim s As Variant, i As Long
    If mReady Then Exit Sub
    P2(0) = 1
    For i = 1 To 32
        P2(i) = P2(i - 1) * 2
    Next
    M32 = P2(32) - 1
    ' 最初の 64 個の素数の立方根の小数部
    s = Split("428a2f98 71374491 b5c0fbcf e9b5dba5 3956c25b 59f111f1 923f82a4 ab1c5ed5 " & _
              "d807aa98 12835b01 243185be 550c7dc3 72be5d74 80deb1fe 9bdc06a7 c19bf174 " & _
              "e49b69c1 efbe4786 0fc19dc6 240ca1cc 2de92c6f 4a7484aa 5cb0a9dc 76f988da " & _
              "983e5152 a831c66d b00327c8 bf597fc7 c6e00bf3 d5a79147 06ca6351 14292967 " & _
              "27b70a85 2e1b2138 4d2c6dfc 53380d13 650a7354 766a0abb 81c2c92e 92722c85 " & _
              "a2bfe8a1 a81a664b c24b8b70 c76c51a3 d192e819 d6990624 f40e3585 106aa070 " & _
              "19a4c116 1e376c08 2748774c 34b0bcb5 391c0cb3 4ed8aa4a 5b9cca4f 682e6ff3 " & _
              "748f82ee 78a5636f 84c87814 8cc70208 90befffa a4506ceb bef9a3f7 c67178f2", " ")
    For i = 0 To 63
        K(i) = HexU32(s(i))
    Next
    mReady = True
End Sub

' "b5c0fbcf" → 3049323471 (CLngLng("&H...") は 32 ビットとして負にしてしまうので直す)
Private Function HexU32(ByVal h As String) As LongLong
    HexU32 = CLngLng("&H" & h)
    If HexU32 < 0 Then HexU32 = HexU32 + P2(32)
End Function

Private Function Add32(ByVal a As LongLong, ByVal b As LongLong) As LongLong
    Add32 = (a + b) And M32
End Function

Private Function Shr(ByVal x As LongLong, ByVal n As Long) As LongLong
    Shr = x \ P2(n)
End Function

Private Function Rotr(ByVal x As LongLong, ByVal n As Long) As LongLong
    Rotr = (x \ P2(n)) Or ((x * P2(32 - n)) And M32)
End Function

' バイト列の SHA-256。戻り値は小文字の16進 64 文字
Public Function Sha256Hex(data() As Byte, ByVal n As Long) As String
    Dim msg() As Byte, total As Long, i As Long, j As Long, blk As Long
    Dim w(0 To 63) As LongLong, h(0 To 7) As LongLong
    Dim a As LongLong, b As LongLong, c As LongLong, d As LongLong
    Dim e As LongLong, f As LongLong, g As LongLong, hh As LongLong
    Dim s0 As LongLong, s1 As LongLong, t1 As LongLong, t2 As LongLong
    Dim bits As LongLong, out As String

    Init
    ' 初期値: 最初の 8 個の素数の平方根の小数部
    h(0) = HexU32("6a09e667"): h(1) = HexU32("bb67ae85")
    h(2) = HexU32("3c6ef372"): h(3) = HexU32("a54ff53a")
    h(4) = HexU32("510e527f"): h(5) = HexU32("9b05688c")
    h(6) = HexU32("1f83d9ab"): h(7) = HexU32("5be0cd19")

    ' パディング: 0x80、0 を詰めて、最後の 8 バイトにビット長 (ビッグエンディアン)
    total = ((n + 8) \ 64 + 1) * 64
    ReDim msg(0 To total - 1)
    For i = 0 To n - 1
        msg(i) = data(i)
    Next
    msg(n) = &H80
    bits = CLngLng(n) * 8
    For i = 0 To 7
        msg(total - 1 - i) = CByte((bits \ P2(8 * i)) And 255)
        If 8 * (i + 1) > 32 Then Exit For         ' 2^32 ビット (512MB) を超える入力は扱わない
    Next

    For blk = 0 To total - 1 Step 64
        For j = 0 To 15
            i = blk + j * 4
            w(j) = CLngLng(msg(i)) * P2(24) + CLngLng(msg(i + 1)) * P2(16) + _
                   CLngLng(msg(i + 2)) * P2(8) + msg(i + 3)
        Next
        For j = 16 To 63
            s0 = Rotr(w(j - 15), 7) Xor Rotr(w(j - 15), 18) Xor Shr(w(j - 15), 3)
            s1 = Rotr(w(j - 2), 17) Xor Rotr(w(j - 2), 19) Xor Shr(w(j - 2), 10)
            w(j) = (w(j - 16) + s0 + w(j - 7) + s1) And M32
        Next

        a = h(0): b = h(1): c = h(2): d = h(3)
        e = h(4): f = h(5): g = h(6): hh = h(7)
        For j = 0 To 63
            s1 = Rotr(e, 6) Xor Rotr(e, 11) Xor Rotr(e, 25)
            t1 = (hh + s1 + ((e And f) Xor ((e Xor M32) And g)) + K(j) + w(j)) And M32
            s0 = Rotr(a, 2) Xor Rotr(a, 13) Xor Rotr(a, 22)
            t2 = (s0 + ((a And b) Xor (a And c) Xor (b And c))) And M32
            hh = g: g = f: f = e
            e = Add32(d, t1)
            d = c: c = b: b = a
            a = Add32(t1, t2)
        Next
        h(0) = Add32(h(0), a): h(1) = Add32(h(1), b)
        h(2) = Add32(h(2), c): h(3) = Add32(h(3), d)
        h(4) = Add32(h(4), e): h(5) = Add32(h(5), f)
        h(6) = Add32(h(6), g): h(7) = Add32(h(7), hh)
    Next

    For i = 0 To 7
        out = out & Right$("0000000" & LCase$(Hex$(h(i))), 8)
    Next
    Sha256Hex = out
End Function

' 文字列 (UTF-8 にして) の SHA-256
Public Function Sha256Text(ByVal s As String) As String
    Dim u() As Byte, n As Long
    n = RtpsBytes.StrToUtf8(s, u)
    If n = 0 Then ReDim u(0 To 0)
    Sha256Text = Sha256Hex(u, n)
End Function
