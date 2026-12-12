Attribute VB_Name = "WordApp"
Option Explicit
'===========================================================
' WordApp: 受信ループと開始・停止 (Excel 版の RtpsApp の Word 版)
'
'  DDS の中身 (RtpsNode / RtpsParse / RtpsNet / RtpsBytes / Sha256 / TypeHash) は
'  Excel 版とまったく同じファイル。ここと WordView・Turtle だけが Word 用
'
'  user32 の SetTimer に AddressOf でコールバックを渡して 50ms ごとに受信箱を覗く。
'  ※受信中に VBA を編集しないこと。コールバック先が消えて Word ごと落ちる。
'===========================================================

Private Declare PtrSafe Function SetTimer Lib "user32" ( _
    ByVal hWnd As LongPtr, ByVal nIDEvent As LongPtr, _
    ByVal uElapse As Long, ByVal lpTimerFunc As LongPtr) As LongPtr
Private Declare PtrSafe Function KillTimer Lib "user32" ( _
    ByVal hWnd As LongPtr, ByVal nIDEvent As LongPtr) As Long
Private Declare PtrSafe Sub Sleep Lib "kernel32" (ByVal dwMilliseconds As Long)
Private Declare PtrSafe Function GetTickCount64 Lib "kernel32" () As LongLong

Private Const SPDP_GROUP As String = "239.255.0.1"
Private Const VAR_TIMER As String = "RtpsTimerId"
Private Const VAR_SOCK As String = "RtpsSockets"
Private Const MAX_PER_TICK As Long = 200
Private Const ANNOUNCE_SEC As Double = 3

Private mSock As LongPtr
Private mTimer As LongPtr
Private mBusy As Boolean
Private mBuf() As Byte
Private mPackets As Long
Private mStatusBase As String
Private mNextHousekeep As Double
Private mNextAnnounce As Double
Private mNextPose As Double
Private mPosePeriod As Double
' 診断: どこで時間を使ったか (秒)
Private mTParse As Double, mTPart As Double, mTNode As Double, mTTurtle As Double, mTHouse As Double
Private mTMax As Double, mTicks As Long, mTView As Double
Private mWorstNode As Double, mWorstMsg As String
Private Const VIEW_BUDGET As Double = 0.1        ' 1 回のタイマーで表の書き換えに使ってよい秒数

'-----------------------------------------------------------
' Word の自動マクロ: 標準モジュールにこの名前で置くと、開いたとき・閉じたときに呼ばれる
'   閉じている最中の文書に書き込むと Word が返ってこなくなるので、
'   AutoClose では状態欄に触らず、タイマーとソケットだけ片付ける
'-----------------------------------------------------------
Public Sub AutoOpen()
    ForgetHandles                    ' 前回保存時の値は別プロセスのものなので捨てる
End Sub

Public Sub AutoClose()
    If mTimer <> 0 Or mSock <> 0 Or RtpsNode.IsOn() Then
        StopListen True              ' タイマーを止めずに閉じると、コールバック先が消えて落ちる
    End If
End Sub

'-----------------------------------------------------------
' ボタン (MACROBUTTON) から呼ぶ
'-----------------------------------------------------------
Public Sub StartListen()
    Dim msg As String
    On Error GoTo Fail
    StopListen
    OpenAll
    mTimer = SetTimer(0, 0, CfgLong("cfg_interval", 50, 10, 1000), AddressOf RtpsTimerProc)
    If mTimer = 0 Then Err.Raise vbObjectError + 10, "WordApp", "SetTimer 失敗"
    RememberHandles
    Exit Sub
Fail:
    msg = Err.Description
    StopListen
    SetStatus "エラー: " & msg
    MsgBox msg, vbExclamation, "受信を開始できません"
End Sub

Public Sub StopListen(Optional ByVal closing As Boolean = False)
    Dim t As LongPtr, lst As String, parts() As String, k As Long
    t = mTimer
    If t = 0 Then t = CLngPtr(Val(RecallText(VAR_TIMER)))
    If t <> 0 Then KillTimer 0, t

    If RtpsNode.IsOn() Or mSock <> 0 Then
        On Error Resume Next
        RtpsNode.StopNode True
        On Error GoTo 0
        If mSock <> 0 Then RtpsNet.CloseSocket mSock
    Else
        lst = RecallText(VAR_SOCK)
        If Len(lst) > 0 Then
            parts = Split(lst, ",")
            For k = 0 To UBound(parts)
                If Val(parts(k)) <> 0 Then RtpsNet.CloseSocket CLngPtr(Val(parts(k)))
            Next
        End If
    End If
    mTimer = 0
    mSock = 0
    If closing Then Exit Sub
    On Error Resume Next
    WordView.FlushView 600                       ' 止めたら、残っている表示を全部書く
    On Error GoTo 0
    ForgetHandles
    If mPackets > 0 Then
        SetStatus "停止中  (受信 " & mPackets & " 件)"
    Else
        SetStatus "停止中"
    End If
End Sub

'-----------------------------------------------------------
' Windows のタイマーから呼ばれる。ここでエラーを外に出すと落ちるので全部握る
'-----------------------------------------------------------
Public Sub RtpsTimerProc(ByVal hWnd As LongPtr, ByVal uMsg As Long, _
                         ByVal idEvent As LongPtr, ByVal dwTime As Long)
    If mSock = 0 Then
        KillTimer 0, idEvent
        Exit Sub
    End If
    If mBusy Then Exit Sub
    mBusy = True
    On Error Resume Next
    PollAll
    If Err.Number <> 0 Then SetStatus "エラー: " & Err.Description: Err.Clear
    mBusy = False
End Sub

'-----------------------------------------------------------
' テスト・自動化用: 指定秒数だけ同期的に動かす (戻り値 = 受信パケット数)
'-----------------------------------------------------------
Public Function ListenFor(ByVal seconds As Double) As Long
    Dim t0 As LongLong, total As Long
    StopListen
    OpenAll
    t0 = GetTickCount64()                        ' Timer は 0 時に 0 へ戻るので、日付をまたぐと終わらなくなる
    Do While GetTickCount64() - t0 < seconds * 1000
        total = total + PollAll()
        DoEvents
        Sleep 20
    Loop
    StopListen
    ListenFor = total
End Function

Public Function ListenForReport(ByVal seconds As Double) As String
    On Error GoTo Fail
    ListenForReport = CStr(ListenFor(seconds)) & " (joined: " & RtpsNet.JoinedIfaces() & ") " & NodeStats()
    Exit Function
Fail:
    ListenForReport = "ERR " & Err.Number & ": " & Err.Description & " [" & Err.Source & "]"
    StopListen
End Function

Public Function NodeStats() As String
    NodeStats = "cmd_vel=" & RtpsNode.UserDataCount() & " pose_sent=" & RtpsNode.PublishedCount() & _
                " readers=" & RtpsNode.MatchedReaders() & " dropped=" & RtpsNode.DroppedCount() & _
                " resent=" & RtpsNode.ResentCount() & " graph_readers=" & RtpsNode.GraphReaders() & _
                " | ms: parse=" & Int(mTParse * 1000) & " participants=" & Int(mTPart * 1000) & _
                " node=" & Int(mTNode * 1000) & " turtle=" & Int(mTTurtle * 1000) & " view=" & Int(mTView * 1000) & _
                " pending_rows=" & WordView.PendingRows() & _
                " housekeep=" & Int(mTHouse * 1000) & " ticks=" & mTicks & " worst_tick=" & Int(mTMax * 1000) & _
                " worst_msg=" & Int(mWorstNode * 1000) & "ms [" & mWorstMsg & "]"
End Function

' テスト用: 設定欄を書き換える (COM から呼ぶ)
Public Sub SetConfig(ByVal tag As String, ByVal v As Variant)
    WordView.SetField tag, CStr(v)
End Sub

'-----------------------------------------------------------
' 中身
'-----------------------------------------------------------
Private Sub OpenAll()
    Dim port As Long, d As Long
    d = CfgLong("cfg_domain", 0, 0, 232)
    port = 7400 + 250 * d
    ReDim mBuf(0 To 65535)
    WordView.ClearTables
    mSock = RtpsNet.OpenMulticast(port, SPDP_GROUP, CfgText("cfg_ifaces", "auto"))
    RtpsNode.StartNode d, CfgText("cfg_ifaces", "auto"), _
                       CfgText("cfg_sub_topic", "rt/turtle1/cmd_vel"), CfgText("cfg_sub_type", "geometry_msgs::msg::dds_::Twist_"), _
                       CfgText("cfg_pub_topic", "rt/turtle1/pose"), CfgText("cfg_pub_type", "turtlesim_msgs::msg::dds_::Pose_"), _
                       CfgText("cfg_name", "word"), "WORD"
    UpsertEndpoint RtpsNode.OwnSub(), SELF_VENDOR, NowPrecise()
    UpsertEndpoint RtpsNode.OwnPub(), SELF_VENDOR, NowPrecise()
    UpsertEndpoint RtpsNode.OwnDisc(), SELF_VENDOR, NowPrecise()
    mPosePeriod = 1# / CfgLong("cfg_hz", 10, 1, 50) / 86400#
    RtpsNode.SetDropRate CfgLong("cfg_drop", 0, 0, 90)
    mNextPose = 0
    mPackets = 0
    mTParse = 0: mTPart = 0: mTNode = 0: mTTurtle = 0: mTHouse = 0: mTMax = 0: mTicks = 0: mTView = 0: mWorstNode = 0: mWorstMsg = ""
    mNextHousekeep = 0
    mNextAnnounce = NowPrecise() + ANNOUNCE_SEC / 86400#
    mStatusBase = "参加中  ドメイン " & d & "  " & RtpsNode.Describe() & _
                  "  [" & RtpsNet.JoinedIfaces() & "]"
    SetStatus mStatusBase
End Sub

Private Function PollAll() As Long
    Dim got As Long, t As Double, c0 As Double, c1 As Double
    c0 = Timer
    got = Drain(mSock)
    got = got + Drain(RtpsNode.MetaSock())
    got = got + Drain(RtpsNode.UserSock())
    mPackets = mPackets + got

    t = NowPrecise()
    c1 = Timer
    Turtle.TurtleStep t
    Turtle.TurtleRender                          ' 描くのはタイマー 1 回につき 1 度
    mTTurtle = mTTurtle + (Timer - c1)
    c1 = Timer
    WordView.FlushView VIEW_BUDGET               ' 表は少しずつ (受信を止めない)
    ' Word は書き換えのたびに「元に戻す」の記録を積む。積もるほど書き換えが遅くなるので毎回捨てる
    ThisDocument.UndoClear
    mTView = mTView + (Timer - c1)
    If t >= mNextPose Then
        Dim x As Double, y As Double, th As Double, lv As Double, av As Double
        Turtle.GetPose x, y, th, lv, av
        RtpsNode.PublishPose x, y, th, lv, av
        mNextPose = t + mPosePeriod
    End If
    If t >= mNextAnnounce Then
        RtpsNode.Announce
        mNextAnnounce = t + ANNOUNCE_SEC / 86400#
    End If
    If t >= mNextHousekeep Then
        c1 = Timer
        CheckLeases t
        RtpsNode.WriterHeartbeats
        SetStatus mStatusBase & "  受信 " & mPackets & " 件 (cmd_vel " & RtpsNode.UserDataCount() & _
                  ")  送信 pose " & RtpsNode.PublishedCount() & " 件 (読み手 " & RtpsNode.MatchedReaders() & _
                  ", 再送 " & RtpsNode.ResentCount() & ")  グラフ読み手 " & RtpsNode.GraphReaders()
        mNextHousekeep = t + 1# / 86400#
        mTHouse = mTHouse + (Timer - c1)
    End If
    mTicks = mTicks + 1
    If Timer - c0 > mTMax Then mTMax = Timer - c0
    PollAll = got
End Function

Private Function Drain(ByVal s As LongPtr) As Long
    Dim k As Long, n As Long, i As Long, got As Long
    Dim ip As String, port As Long, src As String, t As Double, vendor As String
    Dim msg As RtpsMessage

    If s = 0 Then Exit Function
    For k = 1 To MAX_PER_TICK
        n = RtpsNet.RecvFrom(s, mBuf, ip, port)
        If n = RtpsNet.RECV_NONE Then Exit For
        If n = RtpsNet.RECV_FAIL Then
            Err.Raise vbObjectError + 11, "WordApp", "recvfrom 失敗 (" & RtpsNet.LastError() & ")"
        End If
        If n > 0 Then
            Dim c0 As Double, c1 As Double, c2 As Double
            c0 = Timer
            t = NowPrecise()
            src = ip & ":" & port
            msg = RtpsParse.ParseMessage(mBuf, n)
            c1 = Timer
            vendor = msg.Vendor
            If msg.Prefix = RtpsNode.Prefix() Then vendor = SELF_VENDOR
            For i = 1 To RtpsParse.SpdpCount()
                UpsertParticipant RtpsParse.SpdpAt(i), vendor, src, t
            Next
            c2 = Timer
            RtpsNode.HandleMessage msg, mBuf, t
            mTParse = mTParse + (c1 - c0)
            mTPart = mTPart + (c2 - c1)
            mTNode = mTNode + (Timer - c2)
            If Timer - c2 > mWorstNode Then
                mWorstNode = Timer - c2
                mWorstMsg = n & "B " & msg.Vendor & " " & msg.Summary
            End If
            got = got + 1
        End If
    Next
    Drain = got
End Function

Private Function CfgText(ByVal tag As String, ByVal dflt As String) As String
    CfgText = WordView.GetField(tag)
    If Len(CfgText) = 0 Or CfgText = "-" Then CfgText = dflt
End Function

Private Function CfgLong(ByVal tag As String, ByVal dflt As Long, ByVal lo As Long, ByVal hi As Long) As Long
    Dim s As String
    s = CfgText(tag, CStr(dflt))
    If Not IsNumeric(s) Then s = CStr(dflt)
    CfgLong = CLng(Val(s))
    If CfgLong < lo Then CfgLong = lo
    If CfgLong > hi Then CfgLong = hi
End Function

'-----------------------------------------------------------
' タイマーIDとソケットを文書変数に控えておく。
' VBA がリセットされて変数が消えても、停止ボタンで後始末できるように。
'-----------------------------------------------------------
Private Sub RememberHandles()
    SetVar VAR_TIMER, CStr(mTimer)
    SetVar VAR_SOCK, CStr(mSock) & "," & CStr(RtpsNode.MetaSock()) & "," & CStr(RtpsNode.UserSock())
End Sub

' 文書を開いたときにも呼ぶ (前回保存時の値は別プロセスのものなので捨てる)
Public Sub ForgetHandles()
    On Error Resume Next
    ThisDocument.Variables(VAR_TIMER).Delete
    ThisDocument.Variables(VAR_SOCK).Delete
End Sub

Private Sub SetVar(ByVal nm As String, ByVal v As String)
    On Error Resume Next
    ThisDocument.Variables(nm).Delete
    ThisDocument.Variables.Add nm, v
End Sub

Private Function RecallText(ByVal nm As String) As String
    On Error Resume Next
    RecallText = ThisDocument.Variables(nm).Value
End Function
