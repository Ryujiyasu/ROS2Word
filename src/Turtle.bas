Attribute VB_Name = "Turtle"
Option Explicit
'===========================================================
' Turtle: Word の原稿用紙 turtlesim
'
'  - 動き方は Excel 版と同じ (本家 turtlesim に合わせる)
'      画面は 11.088889 四方、亀は (5.544445, 5.544445) 向き 0 から出発
'      cmd_vel を受けたらその速度で進み、1 秒新しい指令が来なければ止まる
'  - 描画は図形を使わず、文字だけ
'      方眼 = レイアウト表の左のセルに 20 行 x 20 文字の全角スペース (原稿用紙と同じ 400 字)
'             (ＭＳ ゴシック、行送りを文字の大きさに固定して正方形にする)
'      亀   = 顔文字風に数マス使う (緑)。向きに合わせて 4 通り
'               （亀）＞   ＜（亀）   上は （亀） の上に ∧、下は下に ∨
'      軌跡 = 亀の向きに合わせた線の文字 ─ │ ／ ＼ (青)。網掛けは使わない
'      亀が通り過ぎたマスは、軌跡の表 (mGrid) から元の文字に戻す
'  - 何文字目かは「セルの先頭 + 行 x 21 + 列」で計算できる
'    (どのマスも 1 文字で、置き換えても長さが変わらないので、位置がずれない)
'===========================================================

Public Const GRID_N As Long = 20                 ' 20 x 20 マス
Public Const LAYOUT_TITLE As String = "layout"   ' レイアウト表の「代替テキストのタイトル」
Public Const CELL_PT As Single = 16.5            ' 1 マスの大きさ (ポイント)
Private Const FIELD As Double = 11.088889        ' turtlesim の画面の大きさ
Private Const HOME As Double = 5.544445
Private Const CMD_TIMEOUT As Double = 1#         ' 秒
Private Const SUBSTEP As Double = 0.016          ' 本家の更新周期 (62.5Hz) に合わせて刻む
Private Const PI As Double = 3.14159265358979
Private Const BLANK As String = "　"             ' 全角スペース
Private Const TRAIL_COLOR As Long = 16733765    ' RGB(69, 86, 255)
Private Const KAME_COLOR As Long = 3312670      ' RGB(30, 140, 50)
Private Const AUTO_COLOR As Long = -16777216     ' wdColorAutomatic

Private mInit As Boolean
Private mX As Double, mY As Double, mTh As Double
Private mVx As Double, mVy As Double, mWz As Double
Private mLastCmd As Double
Private mLastStep As Double
Private mRow As Long, mCol As Long               ' 亀を描いたマス (-1 = まだ)
Private mCount As Long
Private mHitWall As Boolean
Private mGrid() As String                        ' 軌跡の文字 ("" = 何もない)
Private mDir As Long                             ' 描いた亀の向き (0 右 1 上 2 左 3 下)
Private mBodyR(0 To 3) As Long, mBodyC(0 To 3) As Long, mBodyN As Long   ' 亀を描いたマス
Private mTrailN As Long
Private mInfoAt As Double                        ' x / y / θ の表示を最後に書いた時刻 (Timer)
Private mMoved As Boolean                        ' 動いたが、まだ描いていない
Private mCmdDirty As Boolean
Private mCmdLx As Double, mCmdAz As Double, mCmdT As Double

'-----------------------------------------------------------
' 公開 (Excel 版の Turtle と同じ顔ぶれ。RtpsNode は Turtle.OnTwist を呼ぶ)
'-----------------------------------------------------------
Public Sub TurtleReset()
    mX = HOME: mY = HOME: mTh = 0
    mVx = 0: mVy = 0: mWz = 0
    mLastCmd = 0
    mLastStep = 0
    mCount = 0
    mHitWall = False
    mRow = -1: mCol = -1
    ReDim mGrid(0 To GRID_N - 1, 0 To GRID_N - 1)
    mBodyN = 0
    mDir = -1
    mTrailN = 0
    mInit = True
    If FillGrid() Then Draw True
    WordView.SetField "cmd_lx", "-"
    WordView.SetField "cmd_az", "-"
    WordView.SetField "cmd_n", "0"
    WordView.SetField "cmd_t", "-"
    mCmdDirty = False
    mMoved = False
End Sub

' cmd_vel が届いた
Public Sub OnTwist(ByVal lx As Double, ByVal ly As Double, ByVal lz As Double, _
                   ByVal ax As Double, ByVal ay As Double, ByVal az As Double, ByVal t As Double)
    If Not mInit Then TurtleReset
    TurtleStep t                                 ' 直前までの動きを片付けてから速度を変える
    mVx = lx: mVy = ly: mWz = az
    mLastCmd = t
    mCount = mCount + 1
    mCmdLx = lx: mCmdAz = az: mCmdT = t
    mCmdDirty = True                             ' 表示は TurtleRender でまとめて
End Sub

' 画面に反映する (受信ループが 1 回のタイマーにつき 1 度だけ呼ぶ)
'   cmd_vel は 10Hz で届く。届くたびに文書を書き換えると、Word は 1 回ごとに
'   レイアウトと「元に戻す」の記録をするので、処理が追いつかなくなった
Public Sub TurtleRender()
    If Not mInit Then Exit Sub
    If mMoved Then Draw False: mMoved = False
    If mCmdDirty Then
        WordView.SetField "cmd_lx", Format$(mCmdLx, "0.000")
        WordView.SetField "cmd_az", Format$(mCmdAz, "0.000")
        WordView.SetField "cmd_n", CStr(mCount)
        WordView.SetField "cmd_t", Format$(mCmdT, "hh:mm:ss") & Format$((mCmdT * 86400# - Int(mCmdT * 86400#)), ".000")
        mCmdDirty = False
    End If
End Sub

' 時間を進める (受信ループから毎回呼ぶ)
Public Sub TurtleStep(ByVal t As Double)
    Dim dt As Double, n As Long, k As Long, h As Double, nx As Double, ny As Double
    If Not mInit Then Exit Sub
    If mLastStep = 0 Then mLastStep = t: Exit Sub
    dt = (t - mLastStep) * 86400#
    mLastStep = t
    If dt <= 0 Then Exit Sub
    If dt > 1 Then dt = 1                        ' Word が止まっていた分は飛ばす

    If mLastCmd = 0 Or (t - mLastCmd) * 86400# > CMD_TIMEOUT Then
        mVx = 0: mVy = 0: mWz = 0
    End If
    If mVx = 0 And mVy = 0 And mWz = 0 Then Exit Sub

    n = Int(dt / SUBSTEP) + 1
    h = dt / n
    For k = 1 To n
        mTh = mTh + mWz * h
        nx = mX + (Cos(mTh) * mVx - Sin(mTh) * mVy) * h
        ny = mY + (Sin(mTh) * mVx + Cos(mTh) * mVy) * h
        mHitWall = (nx < 0 Or nx > FIELD Or ny < 0 Or ny > FIELD)
        mX = Clamp(nx, 0, FIELD)
        mY = Clamp(ny, 0, FIELD)
    Next
    mTh = NormAngle(mTh)
    mMoved = True                                ' 描くのは TurtleRender
End Sub

' 今の姿勢 (turtlesim/msg/Pose と同じ並び)。指令が途絶えていれば速度は 0
Public Sub GetPose(ByRef x As Double, ByRef y As Double, ByRef th As Double, _
                   ByRef lv As Double, ByRef av As Double)
    If Not mInit Then TurtleReset
    x = mX: y = mY: th = mTh
    lv = mVx: av = mWz
End Sub

' テスト用: 今の姿勢と、軌跡として塗られたマスの数
Public Function PoseText() As String
    PoseText = "x=" & Format$(mX, "0.000") & " y=" & Format$(mY, "0.000") & _
               " theta=" & Format$(mTh, "0.000") & " cmd=" & mCount & " trail=" & mTrailN
End Function

'-----------------------------------------------------------
' 描画
'-----------------------------------------------------------
Private Sub Draw(ByVal force As Boolean)
    Dim cel As Cell, r As Long, c As Long, d As Long, moved As Boolean
    Set cel = GridCell()
    If cel Is Nothing Then Exit Sub
    c = Clamp(Int(mX / FIELD * GRID_N), 0, GRID_N - 1)
    r = GRID_N - 1 - Clamp(Int(mY / FIELD * GRID_N), 0, GRID_N - 1)   ' y は上向き
    d = CLng(Int(NormAngle(mTh) / (PI / 2) + 0.5 + 4)) Mod 4

    moved = (r <> mRow Or c <> mCol)
    If moved Or d <> mDir Or force Then
        EraseBody cel
        If moved And mRow >= 0 Then TrailLine cel, mRow, mCol, r, c
        DrawBody cel, r, c, d
        mRow = r: mCol = c: mDir = d
    End If

    ' 数字の表示は 0.2 秒に 1 回で十分 (Word の書き換えは 1 回でも重い)
    If Not force And Abs(Timer - mInfoAt) < 0.2 Then Exit Sub
    mInfoAt = Timer
    WordView.SetField "pose_x", Format$(mX, "0.0000")
    WordView.SetField "pose_y", Format$(mY, "0.0000")
    WordView.SetField "pose_th", Format$(mTh, "0.0000")
    If mHitWall Then WordView.SetField "wall", "壁にぶつかった" Else WordView.SetField "wall", "-"
End Sub

' 亀の顔文字: 向き d の k 番目の部品 (亀のマスからの行・列のずれと文字)。False = もう部品がない
Private Function BodyPart(ByVal d As Long, ByVal k As Long, ByRef dr As Long, ByRef dc As Long, ByRef ch As String) As Boolean
    Dim sh As Variant
    Select Case d
        Case 0: sh = Array(0, -1, "（", 0, 0, "亀", 0, 1, "）", 0, 2, "＞")
        Case 1: sh = Array(0, -1, "（", 0, 0, "亀", 0, 1, "）", -1, 0, "∧")
        Case 2: sh = Array(0, -2, "＜", 0, -1, "（", 0, 0, "亀", 0, 1, "）")
        Case Else: sh = Array(0, -1, "（", 0, 0, "亀", 0, 1, "）", 1, 0, "∨")
    End Select
    If k * 3 > UBound(sh) Then Exit Function
    dr = sh(k * 3): dc = sh(k * 3 + 1): ch = sh(k * 3 + 2)
    BodyPart = True
End Function

' 亀を描く (方眼からはみ出す部品は描かない)
Private Sub DrawBody(cel As Cell, ByVal r As Long, ByVal c As Long, ByVal d As Long)
    Dim k As Long, dr As Long, dc As Long, ch As String
    mBodyN = 0
    Do While BodyPart(d, k, dr, dc, ch)
        If r + dr >= 0 And r + dr < GRID_N And c + dc >= 0 And c + dc < GRID_N Then
            PaintAt cel, r + dr, c + dc, ch, KAME_COLOR
            mBodyR(mBodyN) = r + dr: mBodyC(mBodyN) = c + dc: mBodyN = mBodyN + 1
        End If
        k = k + 1
    Loop
End Sub

' 亀がいたマスを、軌跡の文字 (なければ全角スペース) に戻す
Private Sub EraseBody(cel As Cell)
    Dim k As Long, ch As String
    For k = 0 To mBodyN - 1
        ch = mGrid(mBodyR(k), mBodyC(k))
        If ch = "" Then ch = BLANK
        PaintAt cel, mBodyR(k), mBodyC(k), ch, TRAIL_COLOR
    Next
    mBodyN = 0
End Sub

' 前のマスから今のマスまで、間を飛ばさないように軌跡を引く (ブレゼンハム)
'   各マスには、亀の向きに合わせた線の文字を置く
'   (マスからマスへの動きで決めると、斜めの道が ─│─│ の階段になる)
Private Sub TrailLine(cel As Cell, ByVal r0 As Long, ByVal c0 As Long, ByVal r1 As Long, ByVal c1 As Long)
    Dim dr As Long, dc As Long, sr As Long, sc As Long, e As Long, e2 As Long
    Dim pr As Long, pc As Long, ch As String
    ch = LineChar(mTh)
    dr = Abs(r1 - r0): dc = Abs(c1 - c0)
    sr = Sgn(r1 - r0): sc = Sgn(c1 - c0)
    e = dc - dr
    Do
        If r0 = r1 And c0 = c1 Then Exit Do
        pr = r0: pc = c0
        e2 = 2 * e
        If e2 > -dr Then e = e - dr: c0 = c0 + sc
        If e2 < dc Then e = e + dc: r0 = r0 + sr
        If mGrid(pr, pc) = "" Then mTrailN = mTrailN + 1
        mGrid(pr, pc) = ch
        PaintAt cel, pr, pc, ch, TRAIL_COLOR
    Loop
End Sub

' 向き (ラジアン) → 線の文字。8 方向に丸めて、向かい合う方向は同じ文字
Private Function LineChar(ByVal th As Double) As String
    Select Case CLng(Int(NormAngle(th) / (PI / 4) + 0.5 + 8)) Mod 4
        Case 0: LineChar = "─"                   ' 右・左
        Case 1: LineChar = "／"                  ' 右上・左下
        Case 2: LineChar = "│"                   ' 上・下
        Case Else: LineChar = "＼"               ' 左上・右下
    End Select
End Function

' r 行 c 列 (どちらも 0 から) のマスの 1 文字を書き換える
Private Sub PaintAt(cel As Cell, ByVal r As Long, ByVal c As Long, ByVal ch As String, _
                    ByVal fore As Long)
    Dim p As Long, rg As Range
    p = cel.Range.Start + r * (GRID_N + 1) + c
    Set rg = ThisDocument.Range(p, p + 1)
    If rg.Text <> ch Then rg.Text = ch
    rg.Font.Color = fore
End Sub

' 診断用: マスを 1 つ書き換える
Public Sub TurtleBench(ByVal k As Long)
    Dim cel As Cell
    Set cel = GridCell()
    PaintAt cel, k Mod GRID_N, 0, "─", TRAIL_COLOR
End Sub

'-----------------------------------------------------------
' 方眼を敷き直す: 20 行 x 20 文字の全角スペース
'-----------------------------------------------------------
Private Function FillGrid() As Boolean
    Dim cel As Cell, lines() As String, k As Long, rg As Range
    Set cel = GridCell()
    If cel Is Nothing Then Exit Function
    ReDim lines(0 To GRID_N - 1)
    For k = 0 To GRID_N - 1
        lines(k) = String$(GRID_N, BLANK)
    Next
    cel.Range.Text = Join(lines, vbCr)
    Set rg = cel.Range
    With rg.Font
        .Name = "ＭＳ ゴシック"
        .NameFarEast = "ＭＳ ゴシック"
        .NameAscii = "ＭＳ ゴシック"
        .NameOther = "ＭＳ ゴシック"
        .Size = CELL_PT
        .Bold = True
        .Spacing = 0
        .Color = AUTO_COLOR
        .Shading.BackgroundPatternColor = AUTO_COLOR
    End With
    With rg.ParagraphFormat
        .LineSpacingRule = wdLineSpaceExactly
        .LineSpacing = CELL_PT
        .SpaceBefore = 0
        .SpaceAfter = 0
        .LeftIndent = 0
        .FirstLineIndent = 0
        .Alignment = wdAlignParagraphLeft
        .DisableLineHeightGrid = True
        .AutoAdjustRightIndent = False
    End With
    rg.NoProofing = True
    FillGrid = True
End Function

Private Function GridCell() As Cell
    Dim t As Table
    For Each t In ThisDocument.Tables
        If t.Title = LAYOUT_TITLE Then
            Set GridCell = t.Cell(1, 1)
            Exit Function
        End If
    Next
End Function

'-----------------------------------------------------------
' 小物
'-----------------------------------------------------------
Private Function Clamp(ByVal v As Double, ByVal lo As Double, ByVal hi As Double) As Double
    If v < lo Then v = lo
    If v > hi Then v = hi
    Clamp = v
End Function

Private Function NormAngle(ByVal a As Double) As Double
    Do While a > PI: a = a - 2 * PI: Loop
    Do While a <= -PI: a = a + 2 * PI: Loop
    NormAngle = a
End Function
