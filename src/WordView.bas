Attribute VB_Name = "WordView"
Option Explicit
'===========================================================
' WordView: 文書への表示 (状態・参加者の表・エンドポイントの表・設定)
'
'  Excel 版のシートの代わりに、Word の部品を使う
'    - 入力欄・表示欄  = コンテンツコントロール (タグで探す)
'    - 参加者一覧など  = 表 (「代替テキスト」のタイトルで探す)
'    - ボタン          = MACROBUTTON フィールド (ダブルクリックで実行)
'===========================================================

Public Const SELF_VENDOR As String = "Word (この文書)"
Public Const ST_ALIVE As String = "生存"
Public Const ST_GONE As String = "退出"
Public Const ST_LOST As String = "途絶"

Private Const T_PART As String = "participants"
Private Const T_EP As String = "endpoints"
Private Const T_CFG As String = "config"
Private Const AUTO_COLOR As Long = -16777216     ' wdColorAutomatic

' 参加者の表の列
Private Const P_STATE As Long = 1
Private Const P_PREFIX As Long = 2
Private Const P_VENDOR As Long = 3
Private Const P_NAME As Long = 4
Private Const P_SRC As Long = 5
Private Const P_LEASE As Long = 6
Private Const P_NCOL As Long = 6

' エンドポイントの表の列
Private Const E_STATE As Long = 1
Private Const E_KIND As Long = 2
Private Const E_TOPIC As Long = 3
Private Const E_TYPE As Long = 4
Private Const E_VENDOR As Long = 5
Private Const E_HASH As Long = 6
Private Const E_NCOL As Long = 6


' 表の中身は、まずメモリ上の表 (モデル) に書く。Word の表へは FlushView が少しずつ写す
'   Word の表は 1 回の書き込みが数十～百ミリ秒かかる。受信のたびに書くと、
'   SEDP がまとめて 20 個届いたときに 1 分止まり、その間の HEARTBEAT に答えられなくなった
Private mCc As Collection                        ' タグ → ContentControl
Private mReuse As Boolean                        ' 組み立て用: 最後の空段落をそのまま使ってよいか

' 参加者のモデル
Private mPartIdx As Collection                   ' GUID プレフィックス → 番号
Private mPN As Long
Private mPVal() As String                        ' (列, 番号) 表示したい文字
Private mPShow() As String                       ' (列, 番号) 表に書いてある文字
Private mPRow() As Long                          ' 表の行 (0 = まだ足していない)
Private mPDirty() As Boolean
Private mPSelf() As Boolean
Private mPSeen() As Double
Private mPLease() As Double

' エンドポイントのモデル
Private mEpIdx As Collection                     ' エンドポイント GUID → 番号
Private mEN As Long
Private mEVal() As String
Private mEShow() As String
Private mERow() As Long
Private mEDirty() As Boolean
Private mESelf() As Boolean
Private mEPfx() As String
Private mEPaint() As Long                        ' 型ハッシュの色: 0 なし / 1 一致 / 2 不一致

'-----------------------------------------------------------
' 受信結果の反映 (モデルに書くだけなので速い)
'-----------------------------------------------------------
Public Sub UpsertParticipant(info As SpdpInfo, ByVal vendor As String, _
                             ByVal src As String, ByVal t As Double)
    Dim i As Long
    If Len(info.Prefix) = 0 Then Exit Sub
    If mPartIdx Is Nothing Then ResetModel
    i = IndexOf(mPartIdx, info.Prefix)
    If i = 0 Then
        mPN = mPN + 1
        If mPN > UBound(mPRow) Then GrowParts
        i = mPN
        mPartIdx.Add i, info.Prefix
        mPSelf(i) = (vendor = SELF_VENDOR)
        PutP i, P_PREFIX, info.Prefix
    End If
    mPSeen(i) = t
    If info.LeaseSec > 0 Then mPLease(i) = info.LeaseSec

    If info.Disposed Then
        PutP i, P_STATE, ST_GONE
        MarkEndpointsOf info.Prefix, ST_GONE
    Else
        PutP i, P_STATE, ST_ALIVE
    End If
    If Len(vendor) > 0 Then PutP i, P_VENDOR, vendor
    If Len(info.EntityName) > 0 Then PutP i, P_NAME, info.EntityName
    If Len(src) > 0 Then PutP i, P_SRC, src
    If info.LeaseSec < 0 Then
        PutP i, P_LEASE, "∞"
    ElseIf info.LeaseSec > 0 Then
        PutP i, P_LEASE, CStr(Round(info.LeaseSec, 1))
    End If
End Sub

' リース期間を過ぎても告知が来ない参加者を「途絶」にする
Public Sub CheckLeases(ByVal t As Double)
    Dim i As Long
    For i = 1 To mPN
        If mPLease(i) > 0 And mPVal(P_STATE, i) = ST_ALIVE Then
            If (t - mPSeen(i)) * 86400# > mPLease(i) Then
                PutP i, P_STATE, ST_LOST
                MarkEndpointsOf mPVal(P_PREFIX, i), ST_LOST
            End If
        End If
    Next
End Sub

' SEDP で知ったエンドポイント (DataWriter / DataReader) を1行ずつ
Public Sub UpsertEndpoint(e As SedpInfo, ByVal vendor As String, ByVal t As Double)
    Dim i As Long, nm As String, mine As String
    If Len(e.EndpointGuid) = 0 Then Exit Sub
    If mEpIdx Is Nothing Then ResetModel
    i = IndexOf(mEpIdx, e.EndpointGuid)
    If i = 0 Then
        If e.Disposed Then Exit Sub                  ' 知らない相手の退出は無視
        mEN = mEN + 1
        If mEN > UBound(mERow) Then GrowEps
        i = mEN
        mEpIdx.Add i, e.EndpointGuid
        mESelf(i) = (vendor = SELF_VENDOR)
        mEPfx(i) = e.ParticipantPrefix
    End If
    If e.Disposed Then
        PutE i, E_STATE, ST_GONE
        Exit Sub
    End If
    PutE i, E_STATE, ST_ALIVE
    If e.IsPub Then PutE i, E_KIND, "発行" Else PutE i, E_KIND, "購読"
    nm = RtpsParse.RosName(e.Topic)
    If Len(nm) = 0 Then nm = e.Topic
    If Len(nm) > 0 Then PutE i, E_TOPIC, nm
    If Len(e.TypeName) > 0 Then PutE i, E_TYPE, TypeHash.RosTypeName(e.TypeName)
    If Len(vendor) > 0 Then PutE i, E_VENDOR, vendor
    If Len(e.TypeHash) > 0 Then
        PutE i, E_HASH, e.TypeHash
        ' 相手の型ハッシュを、Word が自分で計算した同じ型のハッシュと比べる
        '   緑 = 一致   赤 = 不一致   色なし = Word が知らない型 / 自分
        mine = ""
        If Not mESelf(i) Then mine = TypeHash.TypeHashOf(e.TypeName)
        If Len(mine) = 0 Then
            mEPaint(i) = 0
        ElseIf mine = e.TypeHash Then
            mEPaint(i) = 1
        Else
            mEPaint(i) = 2
        End If
    End If
End Sub

' 参加者がいなくなったら、その参加者のエンドポイントも同じ状態にする
Public Sub MarkEndpointsOf(ByVal pfx As String, ByVal state As String)
    Dim i As Long
    For i = 1 To mEN
        If mEPfx(i) = pfx And mEVal(E_STATE, i) = ST_ALIVE Then PutE i, E_STATE, state
    Next
End Sub

Private Sub PutP(ByVal i As Long, ByVal c As Long, ByVal s As String)
    If mPVal(c, i) <> s Then mPVal(c, i) = s: mPDirty(i) = True
End Sub

Private Sub PutE(ByVal i As Long, ByVal c As Long, ByVal s As String)
    If mEVal(c, i) <> s Then mEVal(c, i) = s: mEDirty(i) = True
End Sub

Private Sub GrowParts()
    Dim n As Long
    n = UBound(mPRow) * 2
    ReDim Preserve mPVal(1 To P_NCOL, 1 To n)
    ReDim Preserve mPShow(1 To P_NCOL, 1 To n)
    ReDim Preserve mPRow(1 To n)
    ReDim Preserve mPDirty(1 To n)
    ReDim Preserve mPSelf(1 To n)
    ReDim Preserve mPSeen(1 To n)
    ReDim Preserve mPLease(1 To n)
End Sub

Private Sub GrowEps()
    Dim n As Long
    n = UBound(mERow) * 2
    ReDim Preserve mEVal(1 To E_NCOL, 1 To n)
    ReDim Preserve mEShow(1 To E_NCOL, 1 To n)
    ReDim Preserve mERow(1 To n)
    ReDim Preserve mEDirty(1 To n)
    ReDim Preserve mESelf(1 To n)
    ReDim Preserve mEPfx(1 To n)
    ReDim Preserve mEPaint(1 To n)
End Sub

Private Sub ResetModel()
    Set mPartIdx = New Collection
    Set mEpIdx = New Collection
    mPN = 0
    mEN = 0
    ReDim mPVal(1 To P_NCOL, 1 To 8)
    ReDim mPShow(1 To P_NCOL, 1 To 8)
    ReDim mPRow(1 To 8)
    ReDim mPDirty(1 To 8)
    ReDim mPSelf(1 To 8)
    ReDim mPSeen(1 To 8)
    ReDim mPLease(1 To 8)
    ReDim mEVal(1 To E_NCOL, 1 To 32)
    ReDim mEShow(1 To E_NCOL, 1 To 32)
    ReDim mERow(1 To 32)
    ReDim mEDirty(1 To 32)
    ReDim mESelf(1 To 32)
    ReDim mEPfx(1 To 32)
    ReDim mEPaint(1 To 32)
End Sub

'-----------------------------------------------------------
' モデル → Word の表。budget 秒を使い切ったら続きは次回
'   (受信ループが毎回呼ぶ。少なくとも 1 行は進める)
'-----------------------------------------------------------
Public Sub FlushView(ByVal budget As Double)
    Dim t0 As Double, tb As Table, i As Long, c As Long
    If mPartIdx Is Nothing Then Exit Sub
    t0 = Timer

    Set tb = Nothing
    For i = 1 To mPN
        If mPDirty(i) Then
            If tb Is Nothing Then Set tb = FindTable(T_PART)
            If tb Is Nothing Then Exit For
            If mPRow(i) = 0 Then mPRow(i) = NewRow(tb, mPSelf(i))
            For c = 1 To P_NCOL
                If mPShow(c, i) <> mPVal(c, i) Then
                    tb.Cell(mPRow(i), c).Range.Text = mPVal(c, i)
                    If c = P_STATE Then PaintState tb.Cell(mPRow(i), c), mPVal(c, i)
                    mPShow(c, i) = mPVal(c, i)
                End If
            Next
            mPDirty(i) = False
            If Timer - t0 > budget Then Exit Sub
        End If
    Next

    Set tb = Nothing
    For i = 1 To mEN
        If mEDirty(i) Then
            If tb Is Nothing Then Set tb = FindTable(T_EP)
            If tb Is Nothing Then Exit For
            If mERow(i) = 0 Then mERow(i) = NewRow(tb, mESelf(i))
            For c = 1 To E_NCOL
                If mEShow(c, i) <> mEVal(c, i) Then
                    tb.Cell(mERow(i), c).Range.Text = mEVal(c, i)
                    If c = E_STATE Then PaintState tb.Cell(mERow(i), c), mEVal(c, i)
                    If c = E_HASH Then PaintHash tb.Cell(mERow(i), c), mEPaint(i)
                    mEShow(c, i) = mEVal(c, i)
                End If
            Next
            mEDirty(i) = False
            If Timer - t0 > budget Then Exit Sub
        End If
    Next
End Sub

' 診断: 部品ごとの書き込み 1 回あたりのミリ秒
Public Function BenchReport() As String
    Dim t0 As Double, k As Long, n As Long, tb As Table
    n = 20
    t0 = Timer
    For k = 1 To n: SetField "cmd_n", CStr(k): Next
    BenchReport = "contentcontrol=" & Format$((Timer - t0) * 1000 / n, "0.0")
    t0 = Timer
    For k = 1 To n: Turtle.TurtleBench k: Next
    BenchReport = BenchReport & " gridchar=" & Format$((Timer - t0) * 1000 / n, "0.0")
    Set tb = FindTable(T_PART)
    t0 = Timer
    For k = 1 To n: tb.Cell(1, 6).Range.Text = "x" & k: Next
    BenchReport = BenchReport & " tablecell=" & Format$((Timer - t0) * 1000 / n, "0.0")
    t0 = Timer
    For k = 1 To n: ThisDocument.UndoClear: Next
    BenchReport = BenchReport & " undoclear=" & Format$((Timer - t0) * 1000 / n, "0.0")
End Function

' まだ Word の表に写していない行の数 (テスト用)
Public Function PendingRows() As Long
    Dim i As Long
    For i = 1 To mPN
        If mPDirty(i) Then PendingRows = PendingRows + 1
    Next
    For i = 1 To mEN
        If mEDirty(i) Then PendingRows = PendingRows + 1
    Next
End Function

' 状態のセルに色
Private Sub PaintState(cel As Cell, ByVal st As String)
    Select Case st
        Case ST_ALIVE
            cel.Shading.BackgroundPatternColor = RGB(198, 239, 206)
            cel.Range.Font.Color = RGB(0, 97, 0)
        Case ST_LOST
            cel.Shading.BackgroundPatternColor = RGB(255, 235, 156)
            cel.Range.Font.Color = RGB(156, 87, 0)
        Case Else
            cel.Shading.BackgroundPatternColor = RGB(237, 237, 237)
            cel.Range.Font.Color = RGB(140, 140, 140)
    End Select
End Sub

Private Sub PaintHash(cel As Cell, ByVal how As Long)
    Select Case how
        Case 1
            cel.Shading.BackgroundPatternColor = RGB(198, 239, 206)
            cel.Range.Font.Color = RGB(0, 97, 0)
        Case 2
            cel.Shading.BackgroundPatternColor = RGB(255, 199, 206)
            cel.Range.Font.Color = RGB(156, 0, 6)
    End Select
End Sub

' 末尾に行を足す。新しい行は直前の行の色を引き継ぐので、行ごとまとめて塗り直す
Private Function NewRow(tb As Table, ByVal isSelf As Boolean) As Long
    Dim r As Long
    tb.Rows.Add
    r = tb.Rows.Count
    With tb.Rows(r)
        If isSelf Then
            .Shading.BackgroundPatternColor = RGB(221, 235, 247)
        Else
            .Shading.BackgroundPatternColor = AUTO_COLOR
        End If
        .Range.Font.Color = AUTO_COLOR
        .Range.Font.Bold = False
        .HeadingFormat = False
    End With
    NewRow = r
End Function

' ミリ秒つきの現在時刻 (日付シリアル値。Excel 版と同じ単位)
Public Function NowPrecise() As Double
    NowPrecise = CDbl(Date) + Timer / 86400#
End Function

Public Function StatusText() As String
    StatusText = GetField("status")
End Function

Public Sub SetStatus(ByVal s As String)
    On Error Resume Next
    SetField "status", s
End Sub

' 参加者とエンドポイントの表を見出しだけにする (受信開始のたびに呼ぶ)
Public Sub ClearTables()
    ClearRows FindTable(T_PART)
    ClearRows FindTable(T_EP)
    ResetModel
End Sub

Public Sub ClearAll()
    ClearTables
    Turtle.TurtleReset
End Sub

Private Sub ClearRows(tb As Table)
    If tb Is Nothing Then Exit Sub
    If tb.Rows.Count > 1 Then
        ThisDocument.Range(tb.Rows(2).Range.Start, tb.Rows(tb.Rows.Count).Range.End).Rows.Delete
    End If
End Sub

'-----------------------------------------------------------
' コンテンツコントロール (タグで探す。見つけたものは覚えておく)
'-----------------------------------------------------------
Public Function GetField(ByVal tag As String) As String
    Dim cc As ContentControl
    Set cc = FindCc(tag)
    If cc Is Nothing Then Exit Function
    If cc.ShowingPlaceholderText Then Exit Function
    GetField = Trim$(cc.Range.Text)
End Function

Public Sub SetField(ByVal tag As String, ByVal s As String)
    Dim cc As ContentControl
    Set cc = FindCc(tag)
    If cc Is Nothing Then Exit Sub
    If Len(s) = 0 Then s = "-"                   ' 空にすると「ここをクリック…」が出てしまう
    If cc.Range.Text <> s Then cc.Range.Text = s
End Sub

Private Function FindCc(ByVal tag As String) As ContentControl
    Dim ccs As ContentControls
    If mCc Is Nothing Then Set mCc = New Collection
    On Error Resume Next
    Set FindCc = mCc(tag)
    If Not FindCc Is Nothing Then
        If FindCc.Tag <> tag Then Set FindCc = Nothing    ' 消された部品は触るとエラーになる
    End If
    Err.Clear
    On Error GoTo 0
    If Not FindCc Is Nothing Then Exit Function
    Set ccs = ThisDocument.SelectContentControlsByTag(tag)
    If ccs.Count = 0 Then Exit Function
    Set FindCc = ccs(1)
    On Error Resume Next
    mCc.Remove tag
    mCc.Add FindCc, tag
End Function

'-----------------------------------------------------------
' 表の小物
'-----------------------------------------------------------
Private Function FindTable(ByVal title As String) As Table
    Dim t As Table
    For Each t In ThisDocument.Tables
        If t.Title = title Then
            Set FindTable = t
            Exit Function
        End If
    Next
End Function

Private Function IndexOf(idx As Collection, ByVal key As String) As Long
    On Error Resume Next
    IndexOf = idx(key)
End Function

'===========================================================
' 文書の組み立て (build_word.ps1 から1回だけ呼ぶ。手動で再実行しても可)
'===========================================================
Public Sub SetupDocument()
    Dim d As Document, rg As Range, tb As Table, k As Long

    Set d = ThisDocument
    Set mCc = Nothing
    d.Content.Delete
    mReuse = True
    Do While d.ContentControls.Count > 0
        d.ContentControls(1).Delete False
    Loop

    With d.PageSetup
        .PaperSize = wdPaperA4
        .Orientation = wdOrientPortrait
        .TopMargin = MillimetersToPoints(12)
        .BottomMargin = MillimetersToPoints(12)
        .LeftMargin = MillimetersToPoints(14)
        .RightMargin = MillimetersToPoints(14)
        .LayoutMode = wdLayoutModeDefault        ' 日本語の「文字数と行数」の格子を使わない
    End With
    d.ShowSpellingErrors = False
    d.ShowGrammaticalErrors = False
    With d.Styles(wdStyleNormal)
        .Font.Name = "Meiryo UI"
        .Font.NameFarEast = "Meiryo UI"
        .Font.Size = 9
        .ParagraphFormat.SpaceBefore = 0
        .ParagraphFormat.SpaceAfter = 0
        .ParagraphFormat.LineSpacingRule = wdLineSpaceSingle
        .ParagraphFormat.DisableLineHeightGrid = True
        .NoProofing = True
    End With

    ' 見出し・状態・ボタン
    Set rg = AddPara("【ROS2/VBA】Wordで始めるROS 2  ― 原稿用紙の亀 (cmd_vel を聞き、pose を喋る)")
    rg.Font.Size = 14
    rg.Font.Bold = True
    Set rg = AddPara("状態：")
    AddCcAtEnd rg, "status", "停止中"
    Set rg = AddPara("")
    AddButton rg, "StartListen", "［受信開始］"
    AddButton rg, "StopListen", "［停止］"
    AddButton rg, "TurtleReset", "［亀リセット］"
    AddButton rg, "ClearAll", "［クリア］"
    ParaEnd(rg).InsertAfter "  ← ダブルクリックで実行。受信中は VBA を編集しないこと (先に停止)"
    AddPara ""

    SetupLayout
    AddPara ""

    ' 参加者
    Set rg = AddPara("参加者 (SPDP)")
    rg.Font.Bold = True
    rg.Font.Size = 11
    Set tb = AddTable(T_PART, Array("状態", "GUIDプレフィックス", "DDS実装", "名前", "送信元", "リース(秒)"), _
                      Array(30, 160, 95, 60, 95, 42))
    AddPara ""

    ' エンドポイント
    Set rg = AddPara("エンドポイント (SEDP)  ― 型ハッシュが緑 = Word が自分で計算した値と一致")
    rg.Font.Bold = True
    rg.Font.Size = 11
    Set tb = AddTable(T_EP, Array("状態", "種別", "トピック", "型", "DDS実装", "型ハッシュ (RIHS01)"), _
                      Array(30, 28, 95, 115, 80, 134))
    AddPara ""

    ' 設定
    Set rg = AddPara("設定  (黄色の欄を書き換えてから［受信開始］)")
    rg.Font.Bold = True
    rg.Font.Size = 11
    SetupConfig
    AddPara "受信中は Word が 50ms ごとにソケットを覗きます。編集の取り消し履歴は 1 秒ごとに捨てます (書き換えが多すぎて溜まるため)。"

    Turtle.TurtleReset
    ResetModel
    d.UndoClear
End Sub

' 1 行 2 列の表: 左 = 原稿用紙 (方眼)、右 = 亀の情報
Private Sub SetupLayout()
    Dim tb As Table, rg As Range, info As Cell, lines As Variant, tags As Variant, k As Long, w As Single

    Set rg = AddPara("")
    Set tb = ThisDocument.Tables.Add(rg, 1, 2)
    mReuse = True
    tb.AllowAutoFit = False
    tb.Title = Turtle.LAYOUT_TITLE
    tb.Borders.Enable = False
    tb.TopPadding = 0
    tb.BottomPadding = 0
    tb.LeftPadding = 0
    tb.RightPadding = 0
    tb.Rows.AllowBreakAcrossPages = False
    w = Turtle.GRID_N * Turtle.CELL_PT
    tb.Columns(1).Width = w + 1
    tb.Columns(2).Width = 170
    With tb.Cell(1, 1)
        .Shading.BackgroundPatternColor = RGB(69, 86, 255)   ' 本家 turtlesim の背景色
        .Borders.Enable = True
        .Borders.OutsideLineWidth = wdLineWidth150pt
        .Borders.OutsideColor = RGB(20, 30, 120)
        .VerticalAlignment = wdCellAlignVerticalTop
    End With

    Set info = tb.Cell(1, 2)
    lines = Array("x：", "y：", "θ (rad)：", "", "", "受信した cmd_vel", "linear.x：", "angular.z：", "受信数：", "最終受信：", _
                  "", "ros2 run turtlesim turtle_teleop_key", "で動きます。", "1 秒指令が来ないと止まります", "(本家 turtlesim と同じ)", _
                  "", "マスは全角スペース 1 文字。", "亀 = 矢印の文字、軌跡 = 文字の網掛け。")
    tags = Array("pose_x", "pose_y", "pose_th", "wall", "", "", "cmd_lx", "cmd_az", "cmd_n", "cmd_t", _
                 "", "", "", "", "", "", "", "")
    info.Range.Text = Join(lines, vbCr)
    With info.Range.ParagraphFormat
        .LeftIndent = 10
        .SpaceAfter = 1
    End With
    info.Range.Paragraphs(6).Range.Font.Bold = True
    For k = 12 To 18
        info.Range.Paragraphs(k).Range.Font.Color = RGB(128, 128, 128)
    Next
    For k = UBound(tags) To 0 Step -1
        If Len(tags(k)) > 0 Then AddCcAtEnd info.Range.Paragraphs(k + 1).Range, CStr(tags(k)), "-"
    Next
End Sub

Private Sub SetupConfig()
    Dim tb As Table, items As Variant, k As Long, r As Long, it As Variant
    ' タグ | 項目 | 既定値 | 説明
    items = Array( _
        Array("cfg_domain", "ドメインID", "0", "ROS_DOMAIN_ID と同じ値 (0～232)"), _
        Array("cfg_ifaces", "受信インターフェース", "auto", "auto = マルチキャスト可能な全インターフェース。IP をカンマ区切りでも可"), _
        Array("cfg_interval", "ポーリング間隔(ms)", "50", "SetTimer の間隔"), _
        Array("cfg_sub_topic", "購読するトピック", "rt/turtle1/cmd_vel", "DDS 上の名前 (ROS 2 の /turtle1/cmd_vel)"), _
        Array("cfg_sub_type", "型", "geometry_msgs::msg::dds_::Twist_", "DDS 上の型名"), _
        Array("cfg_name", "ノード名", "word", "ros2 node list に /word と出る"), _
        Array("cfg_pub_topic", "発行するトピック", "rt/turtle1/pose", "DDS 上の名前 (ROS 2 の /turtle1/pose)"), _
        Array("cfg_pub_type", "型", "turtlesim_msgs::msg::dds_::Pose_", "Jazzy 以降。Humble なら turtlesim::msg::dds_::Pose_"), _
        Array("cfg_hz", "発行の頻度(Hz)", "10", "1～50。読み手がいないときは送らない"), _
        Array("cfg_drop", "わざと落とす(%)", "0", "試験用。pose の新規送信をこの割合で送らない"))
    Set tb = AddTable(T_CFG, Array("項目", "値", "説明"), Array(95, 165, 230))
    For k = 0 To UBound(items)
        it = items(k)
        tb.Rows.Add
        r = tb.Rows.Count
        tb.Rows(r).HeadingFormat = False
        tb.Rows(r).Shading.BackgroundPatternColor = AUTO_COLOR
        tb.Rows(r).Range.Font.Bold = False
        tb.Rows(r).Range.Font.Color = AUTO_COLOR
        tb.Cell(r, 1).Range.Text = it(1)
        tb.Cell(r, 3).Range.Text = it(3)
        tb.Cell(r, 3).Range.Font.Color = RGB(89, 89, 89)
        tb.Cell(r, 2).Shading.BackgroundPatternColor = RGB(255, 255, 204)
        AddCcAtEnd tb.Cell(r, 2).Range, CStr(it(0)), CStr(it(2))
    Next
End Sub

' 文書の末尾に段落を足して、その中身の範囲を返す
'   最後の段落が「使ってよい空の段落」(文書の書き始め・表の直後) ならそれを使う
Private Function AddPara(ByVal s As String) As Range
    Dim rg As Range
    Set rg = ThisDocument.Paragraphs.Last.Range
    If mReuse Then
        mReuse = False
    Else
        rg.InsertParagraphAfter
        Set rg = ThisDocument.Paragraphs.Last.Range
    End If
    rg.MoveEnd wdCharacter, -1                   ' 段落記号は外す
    rg.Text = s
    rg.Style = ThisDocument.Styles(wdStyleNormal)
    rg.Font.Reset
    Set AddPara = rg
End Function

' 見出し行だけの表を末尾に足す
Private Function AddTable(ByVal title As String, heads As Variant, widths As Variant) As Table
    Dim rg As Range, tb As Table, k As Long
    Set rg = AddPara("")
    Set tb = ThisDocument.Tables.Add(rg, 1, UBound(heads) + 1)
    mReuse = True                                ' 表の直後には空の段落が残る
    tb.AllowAutoFit = False
    tb.Title = title
    tb.Borders.Enable = True
    tb.Borders.InsideColor = RGB(191, 191, 191)
    tb.Borders.OutsideColor = RGB(127, 127, 127)
    tb.Range.Font.Size = 7.5
    tb.TopPadding = 0
    tb.BottomPadding = 0
    tb.LeftPadding = 2
    tb.RightPadding = 2
    For k = 0 To UBound(heads)
        tb.Cell(1, k + 1).Range.Text = heads(k)
        tb.Columns(k + 1).Width = widths(k)
    Next
    With tb.Rows(1)
        .HeadingFormat = True
        .Shading.BackgroundPatternColor = RGB(34, 58, 94)
        .Range.Font.Color = RGB(255, 255, 255)
        .Range.Font.Bold = True
    End With
    Set AddTable = tb
End Function

' 範囲 (段落やセル) の末尾にテキストのコンテンツコントロールを置く
Private Sub AddCcAtEnd(ByVal rg As Range, ByVal tag As String, ByVal init As String)
    Dim r As Range, cc As ContentControl
    Set r = rg.Duplicate
    If r.Characters.Count > 0 Then
        Dim lastCh As String
        lastCh = Right$(r.Text, 1)
        If lastCh = vbCr Or lastCh = Chr$(7) Then r.MoveEnd wdCharacter, -1
    End If
    r.Collapse wdCollapseEnd
    Set cc = ThisDocument.ContentControls.Add(wdContentControlText, r)
    cc.Tag = tag
    cc.Title = tag
    cc.Range.Text = init
End Sub

' MACROBUTTON フィールド: 表示はただの文字、ダブルクリックでマクロが走る
Private Sub AddButton(ByVal rg As Range, ByVal macro As String, ByVal caption As String)
    Dim f As Field
    Set f = ThisDocument.Fields.Add(ParaEnd(rg), wdFieldMacroButton, macro & " " & caption, False)
    f.Result.Font.Bold = True
    f.Result.Font.Color = RGB(34, 58, 94)
    f.Result.Shading.BackgroundPatternColor = RGB(221, 235, 247)
    ParaEnd(rg).InsertAfter " "
End Sub

' rg の段落の末尾 (段落記号の手前) に置いた、幅 0 の範囲
Private Function ParaEnd(ByVal rg As Range) As Range
    Dim r As Range
    Set r = rg.Paragraphs(1).Range
    r.MoveEnd wdCharacter, -1
    r.Collapse wdCollapseEnd
    Set ParaEnd = r
End Function
