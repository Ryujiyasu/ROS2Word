Attribute VB_Name = "Turtle"
Option Explicit
'===========================================================
' Turtle: Word の原稿用紙 turtlesim
'
'  - 動き方は Excel 版と同じ (本家 turtlesim に合わせる)
'      画面は 11.088889 四方、亀は (5.544445, 5.544445) 向き 0 から出発
'      cmd_vel を受けたらその速度で進み、1 秒新しい指令が来なければ止まる
'  - 描画は図形を使わず、文字だけ
'      方眼 = レイアウト表の左のセルに 44 行 x 44 文字の全角スペース
'             (ＭＳ ゴシック、行送りを文字の大きさに固定して正方形にする)
'      亀   = 向きを表す矢印の文字 (緑の文字網掛け)
'      軌跡 = 全角スペースに薄い青の文字網掛け
'  - 何文字目かは「セルの先頭 + 行 x 45 + 列」で計算できる
'    (どのマスも 1 文字で、置き換えても長さが変わらないので、位置がずれない)
'===========================================================

Public Const GRID_N As Long = 44                 ' 44 x 44 マス
Public Const LAYOUT_TITLE As String = "layout"   ' レイアウト表の「代替テキストのタイトル」
Public Const CELL_PT As Single = 7.5             ' 1 マスの大きさ (ポイント)
Private Const FIELD As Double = 11.088889        ' turtlesim の画面の大きさ
Private Const HOME As Double = 5.544445
Private Const CMD_TIMEOUT As Double = 1#         ' 秒
Private Const SUBSTEP As Double = 0.016          ' 本家の更新周期 (62.5Hz) に合わせて刻む
Private Const PI As Double = 3.14159265358979
Private Const BLANK As String = "　"             ' 全角スペース
Private Const AUTO_COLOR As Long = -16777216     ' wdColorAutomatic

Private mInit As Boolean
Private mX As Double, mY As Double, mTh As Double
Private mVx As Double, mVy As Double, mWz As Double
Private mLastCmd As Double
Private mLastStep As Double
Private mRow As Long, mCol As Long               ' 亀を描いたマス (-1 = まだ)
Private mShown As String                         ' 描いた矢印
Private mCount As Long
Private mHitWall As Boolean
Private mTrail() As Boolean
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
    mShown = ""
    ReDim mTrail(0 To GRID_N - 1, 0 To GRID_N - 1)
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
    Dim cel As Cell, r As Long, c As Long, a As String
    Set cel = GridCell()
    If cel Is Nothing Then Exit Sub
    c = Clamp(Int(mX / FIELD * GRID_N), 0, GRID_N - 1)
    r = GRID_N - 1 - Clamp(Int(mY / FIELD * GRID_N), 0, GRID_N - 1)   ' y は上向き
    a = Arrow(mTh)

    If r <> mRow Or c <> mCol Or force Then
        If mRow >= 0 Then TrailLine cel, mRow, mCol, r, c
        PaintAt cel, r, c, a, RGB(46, 160, 67), RGB(255, 255, 255)
        mRow = r: mCol = c: mShown = a
    ElseIf a <> mShown Then
        PaintAt cel, r, c, a, RGB(46, 160, 67), RGB(255, 255, 255)   ' その場で回転した
        mShown = a
    End If

    ' 数字の表示は 0.2 秒に 1 回で十分 (Word の書き換えは 1 回でも重い)
    If Not force And Abs(Timer - mInfoAt) < 0.2 Then Exit Sub
    mInfoAt = Timer
    WordView.SetField "pose_x", Format$(mX, "0.0000")
    WordView.SetField "pose_y", Format$(mY, "0.0000")
    WordView.SetField "pose_th", Format$(mTh, "0.0000")
    If mHitWall Then WordView.SetField "wall", "壁にぶつかった" Else WordView.SetField "wall", "-"
End Sub

' 前のマスから今のマスまで、間を飛ばさないように軌跡を引く (ブレゼンハム)
Private Sub TrailLine(cel As Cell, ByVal r0 As Long, ByVal c0 As Long, ByVal r1 As Long, ByVal c1 As Long)
    Dim dr As Long, dc As Long, sr As Long, sc As Long, e As Long, e2 As Long
    dr = Abs(r1 - r0): dc = Abs(c1 - c0)
    sr = Sgn(r1 - r0): sc = Sgn(c1 - c0)
    e = dc - dr
    Do
        If r0 = r1 And c0 = c1 Then Exit Do
        PaintAt cel, r0, c0, BLANK, RGB(179, 184, 255), AUTO_COLOR
        If Not mTrail(r0, c0) Then mTrail(r0, c0) = True: mTrailN = mTrailN + 1
        e2 = 2 * e
        If e2 > -dr Then e = e - dr: c0 = c0 + sc
        If e2 < dc Then e = e + dc: r0 = r0 + sr
    Loop
End Sub

' r 行 c 列 (どちらも 0 から) のマスの 1 文字を書き換える
Private Sub PaintAt(cel As Cell, ByVal r As Long, ByVal c As Long, ByVal ch As String, _
                    ByVal back As Long, ByVal fore As Long)
    Dim p As Long, rg As Range
    p = cel.Range.Start + r * (GRID_N + 1) + c
    Set rg = ThisDocument.Range(p, p + 1)
    If rg.Text <> ch Then rg.Text = ch
    rg.Font.Shading.BackgroundPatternColor = back
    rg.Font.Color = fore
End Sub

' 診断用: マスを 1 つ塗る
Public Sub TurtleBench(ByVal k As Long)
    Dim cel As Cell
    Set cel = GridCell()
    PaintAt cel, k Mod GRID_N, 0, BLANK, RGB(179, 184, 255), AUTO_COLOR
End Sub

' 向き (ラジアン) → 8 方向の矢印
Private Function Arrow(ByVal th As Double) As String
    Dim i As Long
    i = CLng(Int(NormAngle(th) / (PI / 4) + 0.5 + 8)) Mod 8
    Arrow = ChrW$(Choose(i + 1, &H2192, &H2197, &H2191, &H2196, &H2190, &H2199, &H2193, &H2198))
End Function

'-----------------------------------------------------------
' 方眼を敷き直す: 44 行 x 44 文字の全角スペース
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
