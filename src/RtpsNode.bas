Attribute VB_Name = "RtpsNode"
Option Explicit
'===========================================================
' RtpsNode: Excel 自身が DDS 参加者として名乗り出る (Lv2～Lv4)
'
'  - SPDP: 「ここにいる」を 239.255.0.1 へ定期的に告知
'  - SEDP: 「このトピックを購読する / 発行する」を相手ごとにユニキャストで告知
'          SEDP は信頼性ありなので HEARTBEAT / ACKNACK / 再送も自前で回す
'  - 相手の SEDP を受け取り、相手の発行・購読の一覧を作る
'  - 購読 (Lv3): マッチした書き手からの Twist を解析して亀を動かす
'                std_msgs/msg/String を購読したら、文字列を受信箱に溜める (NextText で取り出す)
'                購読は最大 MAX_SUBS 個。2 つ目以降は StartNode の moreSubs で渡す
'                ほかの型は、生のサンプル (書き手の GUID と SN つき) を NextSample で取り出す (サービスの要求など)
'  - 追加の書き手: StartNode の morePubs で渡す。RELIABLE で履歴と再送つき、TRANSIENT_LOCAL も可
'                PublishRaw で送る。サービスの応答には related sample identity (要求の書き手 GUID と SN) を付ける
'  - 発行 (Lv4): 亀の姿勢を Pose として、マッチした読み手へ RELIABLE で送る
'                送信履歴を持ち、ACKNACK には再送、履歴から消えた番号には GAP で答える
'
'  GUID プレフィックスの先頭5バイトは "EXCEL" (45 58 43 45 4c)。Word 版は "WORD_"、PowerPoint 版は "PPT__"
'  このモジュールは Excel 版・Word 版・PowerPoint 版で同じファイルを使う (アプリのオブジェクトには触らない)
'===========================================================

Private Declare PtrSafe Sub GetSystemTimeAsFileTime Lib "kernel32" (ByRef ft As Currency)

Private Const SPDP_GROUP As String = "239.255.0.1"
Private Const LEASE_SEC As Long = 30
Private Const EID_MY_READER As String = "00000104"   ' ユーザー定義・キーなしの DataReader (kind 0x04)
Private Const EID_MY_WRITER As String = "00000103"   ' ユーザー定義・キーなしの DataWriter (kind 0x03)
Private Const EID_UNKNOWN As String = "00000000"
Private Const BUILTIN_SET As Long = &H3F             ' SPDP/SEDP(pub,sub) の告知役と検出役
Private Const HIST_DEPTH As Long = 32                ' 発行の送信履歴 (再送できる数)
Private Const MAX_SUBS As Long = 8                   ' 購読できるトピックの数
Private Const MAX_XW As Long = 8                     ' 追加の書き手の数
Private Const XHIST As Long = 16                     ' 追加の書き手の送信履歴
Private Const W_X0 As Long = 10                      ' 追加の書き手 k の読み手は mRdW = W_X0 + k
Private Const PID_RELATED_SAMPLE_IDENTITY As Long = &H83          ' DDS-RPC の標準
Private Const PID_RELATED_SAMPLE_IDENTITY_FAST As Long = &H800F   ' Fast DDS の独自 (古い版はこちらを読む)
Private Const TEXT_Q_MAX As Long = 200               ' 文字列の受信箱に溜めておく数
Public Const TWIST_TYPE As String = "geometry_msgs::msg::dds_::Twist_"
Public Const STRING_TYPE As String = "std_msgs::msg::dds_::String_"

' Lv5: ROS 2 のグラフ情報。ros2 node list はこのトピックで「どの参加者にどのノードがいるか」を知る
Private Const EID_DISC_WRITER As String = "00000203"
Public Const DISC_TOPIC As String = "ros_discovery_info"
Public Const DISC_TYPE As String = "rmw_dds_common::msg::dds_::ParticipantEntitiesInfo_"
Private Const W_POSE As Long = 1                     ' 読み手がマッチした自分の書き手
Private Const W_DISC As Long = 2

' 表示側 (ExcelView / WordView) が用意するもの:
'   Public Sub UpsertEndpoint(e As SedpInfo, ByVal vendor As String, ByVal t As Double)
'   Turtle.OnTwist (cmd_vel が届いたとき)

Private mOn As Boolean
Private mBrand As String             ' GUID プレフィックスの先頭5バイト ("EXCEL" / "WORD_")
Private mPrefix As String
Private mDomain As Long
Private mPid As Long
Private mMcastPort As Long
Private mMetaPort As Long
Private mUserPort As Long
Private mMetaSock As LongPtr
Private mUserSock As LongPtr
Private mIfaces() As String
Private mIfaceN As Long
Private mSubTopic(0 To MAX_SUBS - 1) As String   ' 購読するトピック (0 番が StartNode の topic)
Private mSubType(0 To MAX_SUBS - 1) As String
Private mSubN As Long
Private mPubTopic As String          ' 発行するトピック
Private mPubType As String
Private mName As String
Private mHbCount As Long
Private mAckCount As Long

' 自分の SEDP 告知。DATA サブメッセージの Byte()
'   購読: SN=1～mSubN (読み手 k の告知が SN=k+1)
'   発行: SN=1 (pose の書き手), SN=2 (ros_discovery_info の書き手)
Private mSubAnn(0 To MAX_SUBS - 1) As Variant   ' 読み手ごとの告知 (Byte())
Private mPubAnn() As Byte
Private mDiscAnn() As Byte
Private mDiscData() As Byte          ' ros_discovery_info の唯一のサンプル (SN=1)。TRANSIENT_LOCAL なので後から来た読み手にも渡す

' 相手の参加者
Private mPeerIdx As Collection
Private mPeerPrefix() As String
Private mPeerLocs() As String        ' "ip:port,ip:port" (メタトラフィックのユニキャスト)
Private mPeerUser() As String        ' "ip:port,ip:port" (ユーザーデータのユニキャスト)
Private mPeerAlive() As Boolean
Private mPeerN As Long

' 自分の購読とマッチした相手の DataWriter (エンドポイントGUID → 1)
Private mWriters As Collection
Private mUserData As Long            ' 受け取った Twist の数
Private mTextN As Long               ' 受け取った String の数
Private mTextQ As Collection         ' 文字列の受信箱: Array(トピック, 文字列, 時刻)
Private mDupN As Long                ' 同じデータが 2 度届いて捨てた数
Private mRawQ As Collection          ' 生のサンプルの受信箱: Array(トピック, Byte(), 書き手の GUID, SN, 時刻)

' 追加の書き手 (1 から mXwN)。エンティティ ID のキーは k+2 (1 = pose、2 = ros_discovery_info)
Private mXwN As Long
Private mXwTopic(1 To MAX_XW) As String
Private mXwType(1 To MAX_XW) As String
Private mXwDur(1 To MAX_XW) As Long          ' 0 = VOLATILE, 1 = TRANSIENT_LOCAL
Private mXwSN(1 To MAX_XW) As Double
Private mXwAnn(1 To MAX_XW) As Variant       ' SEDP の告知 (Byte())
Private mXwHist(1 To MAX_XW, 0 To XHIST - 1) As Variant
Private mXwHistSN(1 To MAX_XW, 0 To XHIST - 1) As Double
' 書き手ごとの「最後に受け取った SN」。相手は同じデータを複数の宛先 (インターフェース) へ送ってくるので、
' 2 度目以降は捨てる (BEST_EFFORT で読むので、追い越された古い番号も捨ててよい)
Private mSeenIdx As Collection       ' 書き手の GUID → 番号
Private mSeenSN() As Double
Private mSeenN As Long

' 自分の発行とマッチした相手の DataReader
Private mRdIdx As Collection
Private mRdPrefix() As String
Private mRdEid() As String
Private mRdLocs() As String
Private mRdAlive() As Boolean
Private mRdW() As Long               ' W_POSE / W_DISC
Private mRdN As Long

' 発行の送信履歴 (SN を HIST_DEPTH で割った余りの位置に入れる)
Private mPubSN As Double
Private mHist(0 To HIST_DEPTH - 1) As Variant
Private mHistSN(0 To HIST_DEPTH - 1) As Double
Private mResent As Long
Private mDropPct As Double           ' テスト用: 新規送信をわざと落とす割合 (%)
Private mDropped As Long

' 相手の SEDP 書き手ごとの「次に欲しい SN」
Private mTrkIdx As Collection
Private mTrkNext() As Double
Private mTrkN As Long

'-----------------------------------------------------------
' 公開
'-----------------------------------------------------------
Public Function IsOn() As Boolean
    IsOn = mOn
End Function

Public Function Prefix() As String
    Prefix = mPrefix
End Function

Public Function MetaSock() As LongPtr
    MetaSock = mMetaSock
End Function

Public Function UserSock() As LongPtr
    UserSock = mUserSock
End Function

Public Function Describe() As String
    Describe = "GUID " & mPrefix & "  meta:" & mMetaPort & " user:" & mUserPort
End Function

' 購読したトピックのデータを受け取った件数
Public Function UserDataCount() As Long
    UserDataCount = mUserData
End Function

' 発行した件数 / マッチしている読み手の数 / 再送した件数
Public Function PublishedCount() As Long
    PublishedCount = CLng(mPubSN)
End Function

Public Function MatchedReaders(Optional ByVal which As Long = W_POSE) As Long
    Dim i As Long
    For i = 1 To mRdN
        If mRdAlive(i) And mRdW(i) = which Then MatchedReaders = MatchedReaders + 1
    Next
End Function

' ros_discovery_info を読んでいる相手 (ROS 2 のノードやデーモン) の数
Public Function GraphReaders() As Long
    GraphReaders = MatchedReaders(W_DISC)
End Function

Public Function DiscGuid() As String
    DiscGuid = mPrefix & "." & DotHex(EID_DISC_WRITER)
End Function

Public Function ResentCount() As Long
    ResentCount = mResent
End Function

Public Function DroppedCount() As Long
    DroppedCount = mDropped
End Function

' テスト用: 発行の新規送信を pct % の確率で「送ったことにして送らない」。再送制御の試験に使う
Public Sub SetDropRate(ByVal pct As Double)
    mDropPct = pct
End Sub

' 自分の購読・発行 (エンドポイント一覧に載せる用)
Public Function OwnSub(Optional ByVal k As Long = 0) As SedpInfo
    Dim e As SedpInfo
    e.IsPub = False
    e.EndpointGuid = mPrefix & "." & DotHex(ReaderEid(k))
    e.ParticipantPrefix = mPrefix
    e.Topic = mSubTopic(k)
    e.TypeName = mSubType(k)
    e.Reliability = "BEST_EFFORT"
    e.Durability = "VOLATILE"
    e.TypeHash = TypeHash.TypeHashOf(mSubType(k))
    OwnSub = e
End Function

Public Function SubCount() As Long
    SubCount = mSubN
End Function

Public Function DuplicateCount() As Long
    DuplicateCount = mDupN
End Function

Public Function TextCount() As Long
    TextCount = mTextN
End Function

' 文字列の受信箱から古い順に 1 つ取り出す。空なら False
Public Function NextText(ByRef topic As String, ByRef text As String, ByRef t As Double) As Boolean
    Dim it As Variant
    If mTextQ Is Nothing Then Exit Function
    If mTextQ.Count = 0 Then Exit Function
    it = mTextQ(1)
    mTextQ.Remove 1
    topic = it(0): text = it(1): t = it(2)
    NextText = True
End Function

' 生のサンプルの受信箱から 1 つ取り出す。body は CDR の本体 (先頭 4 バイトがエンカプセレーション)
'   wguid / sn: 送ってきた書き手の GUID (16 進) と番号。サービスの応答を返すときに PublishRaw へ渡す
Public Function NextSample(ByRef topic As String, ByRef body() As Byte, ByRef wguid As String, _
                           ByRef sn As Double, ByRef t As Double) As Boolean
    Dim it As Variant
    If mRawQ Is Nothing Then Exit Function
    If mRawQ.Count = 0 Then Exit Function
    it = mRawQ(1)
    mRawQ.Remove 1
    topic = it(0): body = it(1): wguid = it(2): sn = it(3): t = it(4)
    NextSample = True
End Function

' 追加の書き手 k (1 から) の自分のエンドポイント (一覧に載せる用)
Public Function OwnX(ByVal k As Long) As SedpInfo
    Dim e As SedpInfo
    e.IsPub = True
    e.EndpointGuid = mPrefix & "." & DotHex(XwEid(k))
    e.ParticipantPrefix = mPrefix
    e.Topic = mXwTopic(k)
    e.TypeName = mXwType(k)
    e.Reliability = "RELIABLE"
    If mXwDur(k) = 1 Then e.Durability = "TRANSIENT_LOCAL" Else e.Durability = "VOLATILE"
    e.TypeHash = TypeHash.TypeHashOf(mXwType(k))
    OwnX = e
End Function

Public Function XWriterCount() As Long
    XWriterCount = mXwN
End Function

' 追加の書き手 k で 1 つ送る。body は CDR の本体 (先頭 4 バイトのエンカプセレーションから)
'   relGuid / relSN を渡すと、inline QoS に related sample identity を付ける (サービスの応答)
'   読み手がいなくても履歴には積む (TRANSIENT_LOCAL なら、後から来た読み手にも渡す)
Public Sub PublishRaw(ByVal k As Long, body() As Byte, Optional ByVal relGuid As String = "", _
                      Optional ByVal relSN As Double = 0)
    Dim w As ByteBuf, sm As Long, slot As Long, fl As Long, a As Long
    If Not mOn Or k < 1 Or k > mXwN Then Exit Sub
    mXwSN(k) = mXwSN(k) + 1
    fl = &H1 Or &H4                                  ' E + データ
    If Len(relGuid) > 0 Then fl = fl Or &H2          ' + inline QoS
    BufInit w, 128 + UBound(body) + 1
    sm = SubBegin(w, SM_DATA, fl)
    PutU16LE w, 0
    PutU16LE w, 16
    PutHex w, EID_UNKNOWN
    PutHex w, XwEid(k)
    PutSN w, mXwSN(k)
    If Len(relGuid) > 0 Then
        a = PBegin(w, PID_RELATED_SAMPLE_IDENTITY): PutHex w, relGuid: PutSN w, relSN: PEnd w, a
        a = PBegin(w, PID_RELATED_SAMPLE_IDENTITY_FAST): PutHex w, relGuid: PutSN w, relSN: PEnd w, a
        PutSentinel w
    End If
    PutRaw w, body, 0, UBound(body) + 1
    SubEnd w, sm
    slot = mXwSN(k) Mod XHIST
    mXwHist(k, slot) = TrimBuf(w)
    mXwHistSN(k, slot) = mXwSN(k)
    SendXToReaders k, mXwHist(k, slot)
End Sub

Public Function OwnPub() As SedpInfo
    Dim e As SedpInfo
    e.IsPub = True
    e.EndpointGuid = mPrefix & "." & DotHex(EID_MY_WRITER)
    e.ParticipantPrefix = mPrefix
    e.Topic = mPubTopic
    e.TypeName = mPubType
    e.Reliability = "RELIABLE"
    e.Durability = "VOLATILE"
    e.TypeHash = TypeHash.TypeHashOf(mPubType)
    OwnPub = e
End Function

Public Function OwnDisc() As SedpInfo
    Dim e As SedpInfo
    e.IsPub = True
    e.EndpointGuid = DiscGuid()
    e.ParticipantPrefix = mPrefix
    e.Topic = DISC_TOPIC
    e.TypeName = DISC_TYPE
    e.Reliability = "RELIABLE"
    e.Durability = "TRANSIENT_LOCAL"
    e.TypeHash = TypeHash.TypeHashOf(DISC_TYPE)
    OwnDisc = e
End Function

Public Sub StartNode(ByVal domain As Long, ByVal ifaceList As String, _
                     ByVal topic As String, ByVal typeName As String, _
                     ByVal pubTopic As String, ByVal pubType As String, ByVal nodeName As String, _
                     Optional ByVal brand As String = "EXCEL", Optional ByVal moreSubs As String = "", _
                     Optional ByVal morePubs As String = "")
    ' morePubs: 追加の書き手 "トピック|型|耐久性;…" (耐久性 0 = VOLATILE, 1 = TRANSIENT_LOCAL)
    ' moreSubs: 2 つ目以降の購読 "トピック|型;トピック|型" (例 "rt/comment|std_msgs::msg::dds_::String_")
    Dim p As Long, k As Long, lst As String, parts() As String, tt() As String

    StopNode False
    mBrand = UCase$(brand)
    mDomain = domain
    mSubN = 1
    mSubTopic(0) = topic
    mSubType(0) = typeName
    If Len(moreSubs) > 0 Then
        parts = Split(moreSubs, ";")
        For k = 0 To UBound(parts)
            tt = Split(parts(k), "|")
            If UBound(tt) = 1 And mSubN < MAX_SUBS Then
                mSubTopic(mSubN) = Trim$(tt(0))
                mSubType(mSubN) = Trim$(tt(1))
                mSubN = mSubN + 1
            End If
        Next
    End If
    mXwN = 0
    If Len(morePubs) > 0 Then
        parts = Split(morePubs, ";")
        For k = 0 To UBound(parts)
            tt = Split(parts(k), "|")
            If UBound(tt) >= 1 And mXwN < MAX_XW Then
                mXwN = mXwN + 1
                mXwTopic(mXwN) = Trim$(tt(0))
                mXwType(mXwN) = Trim$(tt(1))
                mXwDur(mXwN) = 0
                If UBound(tt) >= 2 Then mXwDur(mXwN) = Val(tt(2))
            End If
        Next
    End If
    mPubTopic = pubTopic
    mPubType = pubType
    mName = nodeName
    mMcastPort = 7400 + 250 * domain

    ' participantId を 0 から順に試し、メタ用・ユーザー用の2ポートを確保する
    For p = 0 To 119
        mMetaPort = mMcastPort + 10 + 2 * p
        mUserPort = mMetaPort + 1
        mMetaSock = RtpsNet.OpenUnicast(mMetaPort)
        If mMetaSock <> 0 Then
            mUserSock = RtpsNet.OpenUnicast(mUserPort)
            If mUserSock <> 0 Then Exit For
            RtpsNet.CloseSocket mMetaSock
            mMetaSock = 0
        End If
    Next
    If mMetaSock = 0 Then Err.Raise vbObjectError + 20, "RtpsNode", "空きポートがありません"
    mPid = p

    ' 告知に載せる自分の IP (ループバックは他のPCから届かないので、ほかに無いときだけ)
    lst = LCase$(Trim$(ifaceList))
    If lst = "auto" Or lst = "0.0.0.0" Or Len(lst) = 0 Then lst = RtpsNet.LocalMulticastIfaces(mMetaSock)
    parts = Split(lst, ",")
    mIfaceN = 0
    ReDim mIfaces(0 To UBound(parts) + 1)
    For k = 0 To UBound(parts)
        If Trim$(parts(k)) <> "127.0.0.1" And Len(Trim$(parts(k))) > 0 Then
            mIfaces(mIfaceN) = Trim$(parts(k))
            mIfaceN = mIfaceN + 1
        End If
    Next
    If mIfaceN = 0 Then
        mIfaces(0) = "127.0.0.1"
        mIfaceN = 1
    End If

    mPrefix = NewPrefix()
    Set mPeerIdx = New Collection
    Set mTrkIdx = New Collection
    Set mWriters = New Collection
    Set mRdIdx = New Collection
    mUserData = 0
    mTextN = 0
    mDupN = 0
    Set mTextQ = New Collection
    Set mSeenIdx = New Collection
    mSeenN = 0
    Set mRawQ = New Collection
    mPeerN = 0
    mRdN = 0
    mTrkN = 0
    mHbCount = 0
    mAckCount = 0
    mPubSN = 0
    mResent = 0
    mDropped = 0
    For k = 0 To HIST_DEPTH - 1
        mHist(k) = Empty
        mHistSN(k) = 0
    Next
    For k = 0 To mSubN - 1
        mSubAnn(k) = BuildEndpointAnn(0, k)
    Next
    mPubAnn = BuildEndpointAnn(W_POSE)
    For k = 1 To mXwN
        mXwSN(k) = 0
        For p = 0 To XHIST - 1
            mXwHist(k, p) = Empty
            mXwHistSN(k, p) = 0
        Next
        mXwAnn(k) = BuildEndpointAnn(W_X0 + k)
    Next
    mDiscAnn = BuildEndpointAnn(W_DISC)
    mDiscData = BuildDiscData()
    mOn = True
    Announce
End Sub

Public Sub StopNode(Optional ByVal sayGoodbye As Boolean = True)
    Dim w As ByteBuf, i As Long
    If mOn And sayGoodbye Then
        On Error Resume Next
        BuildSpdp w, True
        SendMulticast w
        For i = 1 To mPeerN
            If mPeerAlive(i) Then SendToPeer i, w
        Next
        On Error GoTo 0
    End If
    If mMetaSock <> 0 Then RtpsNet.CloseSocket mMetaSock
    If mUserSock <> 0 Then RtpsNet.CloseSocket mUserSock
    mMetaSock = 0
    mUserSock = 0
    mOn = False
End Sub

' 定期処理 (3秒ごと): SPDP を撒き、相手ごとに SEDP の HEARTBEAT を送る
Public Sub Announce()
    Dim w As ByteBuf, i As Long
    If Not mOn Then Exit Sub
    BuildSpdp w, False
    SendMulticast w
    For i = 1 To mPeerN
        If mPeerAlive(i) Then
            ' マルチキャストが届かない相手 (WSL2 など、ROS_STATIC_PEERS で来た相手) もいるので、
            ' 知っている相手には SPDP をユニキャストでも送る。最初の1通を落とされても、ここで取り戻せる
            SendToPeer i, w
            SendSedpHeartbeats i
        End If
    Next
End Sub

' 受信したメッセージ1通ぶんの処理 (RtpsParse.ParseMessage の直後に呼ぶ)
Public Sub HandleMessage(msg As RtpsMessage, b() As Byte, ByVal t As Double)
    Dim i As Long, ev As RtpsEvent
    If Not mOn Or Not msg.Valid Then Exit Sub
    If msg.Prefix = mPrefix Then Exit Sub            ' 自分の声のこだま

    For i = 1 To RtpsParse.SpdpCount()
        OnSpdp RtpsParse.SpdpAt(i)
    Next
    For i = 1 To RtpsParse.EventCount()
        ev = RtpsParse.EventAt(i)
        If Len(ev.DstPrefix) = 0 Or ev.DstPrefix = mPrefix Then
            Select Case ev.Kind
                Case EV_DATA
                    If ev.SedpIndex > 0 Then
                        OnSedpData msg, ev, t
                    ElseIf ev.PayloadLen > 0 Then
                        OnUserData msg, ev, b, t
                    End If
                Case EV_HB: OnHeartbeat msg.Prefix, ev
                Case EV_ACKNACK: OnAckNack msg.Prefix, ev
                Case EV_GAP: OnGap msg.Prefix, ev
            End Select
        End If
    Next
End Sub

'-----------------------------------------------------------
' 発行 (Lv4)
'-----------------------------------------------------------
' turtlesim/msg/Pose = float32 x, y, theta, linear_velocity, angular_velocity
Public Sub PublishPose(ByVal x As Double, ByVal y As Double, ByVal th As Double, _
                       ByVal lv As Double, ByVal av As Double)
    Dim w As ByteBuf, sm As Long, slot As Long
    If Not mOn Then Exit Sub
    If MatchedReaders() = 0 Then Exit Sub            ' 聞き手がいないなら喋らない

    mPubSN = mPubSN + 1
    BufInit w, 128
    sm = SubBegin(w, SM_DATA, &H1 Or &H4)            ' E + データ
    PutU16LE w, 0
    PutU16LE w, 16
    PutHex w, EID_UNKNOWN                            ' 宛先の読み手は INFO_DST の参加者の中の該当者全員
    PutHex w, EID_MY_WRITER
    PutSN w, mPubSN
    PutHex w, "00010000"                             ' CDR_LE
    PutF32LE w, x
    PutF32LE w, y
    PutF32LE w, th
    PutF32LE w, lv
    PutF32LE w, av
    SubEnd w, sm

    slot = mPubSN Mod HIST_DEPTH
    mHist(slot) = TrimBuf(w)
    mHistSN(slot) = mPubSN
    If mDropPct > 0 Then
        If Rnd * 100 < mDropPct Then mDropped = mDropped + 1: Exit Sub   ' 履歴には残すが送らない
    End If
    SendUserToReaders mHist(slot)
End Sub

' 1秒ごと: マッチした読み手へ「1～N 番まで持っている」と知らせる
Public Sub WriterHeartbeats()
    Dim i As Long, w As ByteBuf, k As Long
    If Not mOn Then Exit Sub
    For i = 1 To mRdN
        If mRdAlive(i) Then
            BufInit w, 128
            PutHeader w
            PutInfoDst w, mRdPrefix(i)
            If mRdW(i) = W_DISC Then
                PutHeartbeat w, mRdEid(i), EID_DISC_WRITER, 1, 1
            ElseIf mRdW(i) > W_X0 Then
                k = mRdW(i) - W_X0
                PutHeartbeat w, mRdEid(i), XwEid(k), XFirst(k), mXwSN(k)
            Else
                PutHeartbeat w, mRdEid(i), EID_MY_WRITER, FirstAvail(), mPubSN
            End If
            SendToLocs mRdLocs(i), w
        End If
    Next
End Sub

' ros_discovery_info のサンプル (SN=1) を読み手 r へ送る
Private Sub SendDiscTo(ByVal r As Long)
    Dim w As ByteBuf
    BufInit w, 256
    PutHeader w
    PutInfoDst w, mRdPrefix(r)
    PutInfoTs w
    PutRaw w, mDiscData, 0, UBound(mDiscData) + 1
    PutHeartbeat w, mRdEid(r), EID_DISC_WRITER, 1, 1
    SendToLocs mRdLocs(r), w
End Sub

Private Sub OnDiscAckNack(ByVal src As String, ev As RtpsEvent)
    Dim r As Long, b As Long
    r = ReaderIndex(src & "." & DotHex(ev.ReaderId))
    If r = 0 Then Exit Sub
    For b = 0 To ev.NumBits - 1
        If RtpsParse.SnBit(ev, b) And ev.First + b = 1 Then
            SendDiscTo r
            mResent = mResent + 1
            Exit Sub
        End If
    Next
End Sub

Private Function FirstAvail() As Double
    FirstAvail = mPubSN - HIST_DEPTH + 1
    If FirstAvail < 1 Then FirstAvail = 1
End Function

' 新しいサンプルを、マッチしている読み手の参加者ごとに1回ずつ送る
Private Sub SendUserToReaders(ByVal sub_ As Variant)
    Dim i As Long, w As ByteBuf, done As New Collection, d() As Byte, seen As Boolean
    d = sub_
    For i = 1 To mRdN
        If mRdAlive(i) And mRdW(i) = W_POSE Then
            seen = False
            On Error Resume Next
            seen = (done(mRdPrefix(i)) = 1)
            On Error GoTo 0
            If Not seen Then
                done.Add 1, mRdPrefix(i)
                BufInit w, 192
                PutHeader w
                PutInfoDst w, mRdPrefix(i)
                PutInfoTs w
                PutRaw w, d, 0, UBound(d) + 1
                ' HEARTBEAT を相乗りさせ、欠番があればすぐ ACKNACK してもらう
                PutHeartbeat w, mRdEid(i), EID_MY_WRITER, FirstAvail(), mPubSN
                SendToLocs mRdLocs(i), w
            End If
        End If
    Next
End Sub

' 読み手から「この番号をくれ」: 履歴にあれば再送、もう無ければ GAP で「欠番」と伝える
Private Sub OnUserAckNack(ByVal src As String, ev As RtpsEvent)
    Dim r As Long, w As ByteBuf, b As Long, sn As Double, slot As Long, d() As Byte
    Dim first As Double, any_ As Boolean, sm As Long
    r = ReaderIndex(src & "." & DotHex(ev.ReaderId))
    If r = 0 Then Exit Sub
    If mRdW(r) <> W_POSE Then Exit Sub
    If ev.NumBits = 0 Then Exit Sub                  ' 純粋な「受け取った」
    first = FirstAvail()

    BufInit w, 512
    PutHeader w
    PutInfoDst w, mRdPrefix(r)
    PutInfoTs w
    If ev.First < first Then
        sm = SubBegin(w, SM_GAP, &H1)
        PutHex w, mRdEid(r)
        PutHex w, EID_MY_WRITER
        PutSN w, ev.First                            ' gapStart
        PutSN w, first                               ' gapList.bitmapBase
        PutU32LE w, 0                                ' gapList.numBits (ビットマップなし)
        SubEnd w, sm
        any_ = True
    End If
    For b = 0 To ev.NumBits - 1
        If RtpsParse.SnBit(ev, b) Then
            sn = ev.First + b
            If sn >= first And sn <= mPubSN Then
                slot = sn Mod HIST_DEPTH
                If mHistSN(slot) = sn Then
                    d = mHist(slot)
                    PutRaw w, d, 0, UBound(d) + 1
                    mResent = mResent + 1
                    any_ = True
                End If
            End If
        End If
    Next
    If any_ Then
        PutHeartbeat w, mRdEid(r), EID_MY_WRITER, first, mPubSN
        SendToLocs mRdLocs(r), w
    End If
End Sub

'-----------------------------------------------------------
' 受信側の処理
'-----------------------------------------------------------
Private Sub OnSpdp(sp As SpdpInfo)
    Dim i As Long, k As Long, locs As String, w As ByteBuf
    If sp.Prefix = mPrefix Or Len(sp.Prefix) = 0 Then Exit Sub
    i = PeerIndex(sp.Prefix)
    If sp.Disposed Then
        If i > 0 Then mPeerAlive(i) = False
        For k = 1 To mRdN
            If mRdPrefix(k) = sp.Prefix Then mRdAlive(k) = False
        Next
        Exit Sub
    End If
    locs = UdpV4Locators(sp.MetaUni)
    If i = 0 Then
        If Len(locs) = 0 Then Exit Sub
        mPeerN = mPeerN + 1
        ReDim Preserve mPeerPrefix(1 To mPeerN)
        ReDim Preserve mPeerLocs(1 To mPeerN)
        ReDim Preserve mPeerUser(1 To mPeerN)
        ReDim Preserve mPeerAlive(1 To mPeerN)
        mPeerPrefix(mPeerN) = sp.Prefix
        mPeerIdx.Add mPeerN, sp.Prefix
        i = mPeerN
    End If
    If Len(locs) > 0 Then mPeerLocs(i) = locs
    If Len(UdpV4Locators(sp.DefUni)) > 0 Then mPeerUser(i) = UdpV4Locators(sp.DefUni)
    If Not mPeerAlive(i) Then
        ' 新しい相手: 待たせないよう、すぐに自己紹介と SEDP の告知を直接送る
        mPeerAlive(i) = True
        BuildSpdp w, False
        SendToPeer i, w
        SendSedp i, EID_SUB_W
        SendSedp i, EID_PUB_W
    End If
End Sub

Private Sub OnSedpData(msg As RtpsMessage, ev As RtpsEvent, ByVal t As Double)
    Dim k As Long, j As Long, ep As SedpInfo
    k = Tracker(msg.Prefix, ev.WriterId)
    If ev.SN = mTrkNext(k) Then mTrkNext(k) = ev.SN + 1
    ep = RtpsParse.SedpAt(ev.SedpIndex)
    UpsertEndpoint ep, msg.Vendor, t

    If ep.IsPub Then
        ' 同じトピック・同じ型の発行者 = 自分の購読とマッチする書き手
        On Error Resume Next
        mWriters.Remove ep.EndpointGuid
        On Error GoTo 0
        If Not ep.Disposed Then
            For j = 0 To mSubN - 1
                If ep.Topic = mSubTopic(j) And ep.TypeName = mSubType(j) Then
                    mWriters.Add j + 1, ep.EndpointGuid  ' どの読み手とマッチしたか (1 から)
                    Exit For
                End If
            Next
        End If
    Else
        ' 同じトピック・同じ型の購読者 = 自分の発行とマッチする読み手
        MatchReader ep
    End If
End Sub

Private Sub MatchReader(ep As SedpInfo)
    Dim r As Long, pfx As String, locs As String, i As Long, which As Long, wasAlive As Boolean
    r = ReaderIndex(ep.EndpointGuid)
    If ep.Topic = mPubTopic And ep.TypeName = mPubType Then
        which = W_POSE
    ElseIf ep.Topic = DISC_TOPIC And ep.TypeName = DISC_TYPE Then
        which = W_DISC
    Else
        For i = 1 To mXwN
            If ep.Topic = mXwTopic(i) And ep.TypeName = mXwType(i) Then which = W_X0 + i: Exit For
        Next
    End If
    If ep.Disposed Or which = 0 Then
        If r > 0 Then mRdAlive(r) = False
        Exit Sub
    End If
    pfx = Left$(ep.EndpointGuid, 35)
    locs = UdpV4Locators(ep.UniLocs)
    If Len(locs) = 0 Then
        i = PeerIndex(pfx)
        If i > 0 Then locs = mPeerUser(i)
    End If
    If Len(locs) = 0 Then Exit Sub                   ' 宛先がわからない
    If r = 0 Then
        mRdN = mRdN + 1
        ReDim Preserve mRdPrefix(1 To mRdN)
        ReDim Preserve mRdEid(1 To mRdN)
        ReDim Preserve mRdLocs(1 To mRdN)
        ReDim Preserve mRdAlive(1 To mRdN)
        ReDim Preserve mRdW(1 To mRdN)
        mRdIdx.Add mRdN, ep.EndpointGuid
        r = mRdN
    End If
    wasAlive = mRdAlive(r)
    mRdPrefix(r) = pfx
    mRdEid(r) = Replace(Mid$(ep.EndpointGuid, 37), ".", "")
    mRdLocs(r) = locs
    mRdW(r) = which
    mRdAlive(r) = True
    ' TRANSIENT_LOCAL: 新しい読み手には、手持ちのサンプルを待たせずに渡す
    If which = W_DISC And Not wasAlive Then SendDiscTo r
    If which > W_X0 And Not wasAlive Then
        If mXwDur(which - W_X0) = 1 Then SendXHistTo r, which - W_X0
    End If
End Sub

' 購読したトピックのデータ。マッチ済みの書き手か、自分の読み手宛てのものだけ受け取る
Private Sub OnUserData(msg As RtpsMessage, ev As RtpsEvent, b() As Byte, ByVal t As Double)
    Dim wguid As String, k As Long, v(0 To 5) As Double, s As String
    wguid = msg.Prefix & "." & DotHex(ev.WriterId)
    For k = mSubN - 1 To 0 Step -1                   ' 宛先が自分の読み手のどれか
        If ev.ReaderId = ReaderEid(k) Then Exit For
    Next
    If k < 0 Then k = MatchedSub(wguid)              ' 宛先なしなら、マッチした書き手から
    If k < 0 Then Exit Sub
    If Not FreshSN(wguid, ev.SN) Then mDupN = mDupN + 1: Exit Sub
    Select Case mSubType(k)
        Case TWIST_TYPE
            If Not DecodeTwist(b, ev.PayloadAt, ev.PayloadLen, v) Then Exit Sub
            mUserData = mUserData + 1
            Turtle.OnTwist v(0), v(1), v(2), v(3), v(4), v(5), t
        Case STRING_TYPE
            If Not DecodeString(b, ev.PayloadAt, ev.PayloadLen, s) Then Exit Sub
            mTextN = mTextN + 1
            If mTextQ.Count >= TEXT_Q_MAX Then mTextQ.Remove 1   ' 溜まりすぎたら古いものを捨てる
            mTextQ.Add Array(mSubTopic(k), s, t)
        Case Else
            ' 知らない型: 本体をそのまま渡す (サービスの要求なら、応答に要求の書き手 GUID と SN が要る)
            Dim raw() As Byte
            If ev.PayloadLen <= 0 Then Exit Sub
            ReDim raw(0 To ev.PayloadLen - 1)
            CopyBytes b, ev.PayloadAt, raw, ev.PayloadLen
            If mRawQ.Count >= TEXT_Q_MAX Then mRawQ.Remove 1
            mRawQ.Add Array(mSubTopic(k), raw, msg.Prefix & ev.WriterId, ev.SN, t)
    End Select
End Sub

' std_msgs/msg/String = string data
'   CDR の文字列は「長さ (末尾の NUL を含む、uint32)」+ UTF-8 のバイト列 + NUL
'   XCDR2 の appendable (D_CDR2) なら、先頭に 4 バイトの DHEADER が付く
Private Function DecodeString(b() As Byte, ByVal p As Long, ByVal n As Long, ByRef s As String) As Boolean
    Dim kind As Long, le As Boolean, pos As Long, ln As Double
    If n < 4 + 4 Then Exit Function
    kind = CLng(b(p)) * 256 + b(p + 1)
    If kind > 9 Or kind = 2 Or kind = 3 Or kind = 4 Or kind = 5 Then Exit Function
    le = ((kind And 1) = 1)
    pos = p + 4
    If kind = 8 Or kind = 9 Then pos = pos + 4       ' DHEADER
    If pos + 4 > p + n Then Exit Function
    ln = U32(b, pos, le)
    pos = pos + 4
    If ln < 1 Or pos + ln > p + n Then Exit Function
    s = Utf8ToStr(b, pos, CLng(ln) - 1)              ' 末尾の NUL は除く
    DecodeString = True
End Function

' geometry_msgs/msg/Twist = Vector3 linear + Vector3 angular (どちらも float64 x 3)
'   本体の先頭4バイトはエンカプセレーション
'     00 00 = CDR_BE   00 01 = CDR_LE   (XCDR1)
'     00 06 = CDR2_BE  00 07 = CDR2_LE  (XCDR2, final 型)
'     00 08 = D_CDR2_BE 00 09 = D_CDR2_LE (XCDR2, appendable 型: 構造体ごとに4バイトの DHEADER が付く)
'   CDR のアライメントは本体の先頭から数える。float64 は XCDR1 なら8、XCDR2 なら4バイト境界
Private Function DecodeTwist(b() As Byte, ByVal p As Long, ByVal n As Long, v() As Double) As Boolean
    Dim kind As Long, le As Boolean, dheader As Boolean, align As Long
    Dim base As Long, pos As Long, k As Long, j As Long
    If n < 4 + 48 Then Exit Function
    kind = CLng(b(p)) * 256 + b(p + 1)
    Select Case kind
        Case 0, 1: align = 8
        Case 6, 7: align = 4
        Case 8, 9: align = 4: dheader = True
        Case Else: Exit Function
    End Select
    le = ((kind And 1) = 1)
    base = p + 4
    pos = base
    If dheader Then pos = pos + 4                ' Twist の DHEADER
    For k = 0 To 1                               ' linear, angular
        If dheader Then pos = AlignPos(pos, base, 4) + 4      ' Vector3 の DHEADER
        For j = 0 To 2
            pos = AlignPos(pos, base, align)
            If pos + 8 > p + n Then Exit Function
            v(k * 3 + j) = F64(b, pos, le)
            pos = pos + 8
        Next
    Next
    DecodeTwist = True
End Function

' 相手の SEDP 書き手から「1～N 番まで持っている」と言われたら、足りない番号を ACKNACK で頼む
Private Sub OnHeartbeat(ByVal src As String, ev As RtpsEvent)
    Dim i As Long, k As Long, myReader As String, missing As Double
    Select Case ev.WriterId
        Case EID_PUB_W: myReader = EID_PUB_R
        Case EID_SUB_W: myReader = EID_SUB_R
        Case Else: Exit Sub                          ' ユーザーデータは BEST_EFFORT で読むので返事しない
    End Select
    i = PeerIndex(src)
    If i = 0 Then Exit Sub
    k = Tracker(src, ev.WriterId)
    If mTrkNext(k) < ev.First Then mTrkNext(k) = ev.First
    If ev.Last >= mTrkNext(k) Then
        missing = ev.Last - mTrkNext(k) + 1
        If missing > 256 Then missing = 256
        SendAckNack i, myReader, ev.WriterId, mTrkNext(k), CLng(missing)
    ElseIf Not ev.Final Then
        SendAckNack i, myReader, ev.WriterId, mTrkNext(k), 0
    End If
End Sub

' 相手の読み手から「この番号をくれ」と言われたら再送する
Private Sub OnAckNack(ByVal src As String, ev As RtpsEvent)
    Dim i As Long, b As Long, want As Boolean
    Select Case ev.WriterId
        Case EID_MY_WRITER
            OnUserAckNack src, ev
        Case EID_DISC_WRITER
            OnDiscAckNack src, ev
        Case EID_SUB_W, EID_PUB_W
            ' SEDP の告知は数件だけなので、欠けていたら全部送り直す
            For b = 0 To ev.NumBits - 1
                If RtpsParse.SnBit(ev, b) Then want = True
            Next
            i = PeerIndex(src)
            If want And i > 0 Then SendSedp i, ev.WriterId
        Case Else
            For i = 1 To mXwN
                If ev.WriterId = XwEid(i) Then OnXAckNack src, ev, i: Exit Sub
            Next
    End Select
End Sub

Private Sub OnGap(ByVal src As String, ev As RtpsEvent)
    Dim k As Long
    If ev.WriterId <> EID_PUB_W And ev.WriterId <> EID_SUB_W Then Exit Sub
    k = Tracker(src, ev.WriterId)
    If ev.First <= mTrkNext(k) And ev.Last > mTrkNext(k) Then mTrkNext(k) = ev.Last
    Do While mTrkNext(k) - ev.Last < ev.NumBits And mTrkNext(k) >= ev.Last
        If Not RtpsParse.SnBit(ev, CLng(mTrkNext(k) - ev.Last)) Then Exit Do
        mTrkNext(k) = mTrkNext(k) + 1
    Loop
End Sub

'-----------------------------------------------------------
' 送信メッセージの組み立て
'-----------------------------------------------------------
Private Sub PutHeader(w As ByteBuf)
    PutHex w, "52545053"         ' "RTPS"
    PutU8 w, 2: PutU8 w, 3       ' プロトコル 2.3
    PutU8 w, 0: PutU8 w, 0       ' ベンダーID: 未登録 (0.0)
    PutHex w, mPrefix
End Sub

Private Sub PutInfoTs(w As ByteBuf)
    Dim ft As Currency, sec As Double
    GetSystemTimeAsFileTime ft                       ' 1601年からの100ns (Currency は ×10000 済み)
    sec = CDbl(ft) * 10000# / 10000000# - 11644473600#
    PutU8 w, SM_INFO_TS: PutU8 w, 1: PutU16LE w, 8
    PutU32LE w, Int(sec)
    PutU32LE w, Int((sec - Int(sec)) * 4294967296#)
End Sub

Private Sub PutInfoDst(w As ByteBuf, ByVal peerPrefix As String)
    PutU8 w, SM_INFO_DST: PutU8 w, 1: PutU16LE w, 12
    PutHex w, peerPrefix
End Sub

' サブメッセージの開始。戻り値 = 長さ欄の位置
Private Function SubBegin(w As ByteBuf, ByVal id As Long, ByVal flags As Long) As Long
    PutU8 w, id
    PutU8 w, flags
    SubBegin = w.n
    PutU16LE w, 0
End Function

Private Sub SubEnd(w As ByteBuf, ByVal lenAt As Long)
    PatchU16LE w, lenAt, w.n - (lenAt + 2)
End Sub

' パラメータの開始。戻り値 = 長さ欄の位置
Private Function PBegin(w As ByteBuf, ByVal pid As Long) As Long
    PutU16LE w, pid
    PBegin = w.n
    PutU16LE w, 0
End Function

Private Sub PEnd(w As ByteBuf, ByVal lenAt As Long)
    Pad4 w, lenAt + 2
    PatchU16LE w, lenAt, w.n - (lenAt + 2)
End Sub

Private Sub PutSentinel(w As ByteBuf)
    PutU16LE w, PID_SENTINEL
    PutU16LE w, 0
End Sub

Private Sub PutLocatorParam(w As ByteBuf, ByVal pid As Long, ByVal ip As String, ByVal port As Long)
    Dim a As Long, parts() As String, k As Long
    a = PBegin(w, pid)
    PutU32LE w, 1                                ' LOCATOR_KIND_UDPv4
    PutU32LE w, port
    For k = 1 To 12: PutU8 w, 0: Next
    parts = Split(ip, ".")
    For k = 0 To 3: PutU8 w, CLng(parts(k)): Next
    PEnd w, a
End Sub

' SPDP: 参加者の告知 (dispose = True なら退出の通知)
Private Sub BuildSpdp(w As ByteBuf, ByVal dispose As Boolean)
    Dim sm As Long, a As Long, k As Long, u() As Byte, n As Long

    BufInit w
    PutHeader w
    PutInfoTs w
    If dispose Then
        sm = SubBegin(w, SM_DATA, &H1 Or &H2 Or &H8)       ' E + インラインQoS + キーのみ
    Else
        sm = SubBegin(w, SM_DATA, &H1 Or &H4)              ' E + データ
    End If
    PutU16LE w, 0                    ' extraFlags
    PutU16LE w, 16                   ' octetsToInlineQos
    PutHex w, EID_SPDP_R
    PutHex w, EID_SPDP_W
    PutSN w, 1

    If dispose Then
        a = PBegin(w, PID_KEY_HASH): PutHex w, mPrefix & EID_PARTICIPANT: PEnd w, a
        a = PBegin(w, PID_STATUS_INFO): PutHex w, "00000003": PEnd w, a
        PutSentinel w
    End If

    PutHex w, "00030000"             ' PL_CDR_LE
    a = PBegin(w, PID_PARTICIPANT_GUID): PutHex w, mPrefix & EID_PARTICIPANT: PEnd w, a
    If Not dispose Then
        a = PBegin(w, PID_PROTOCOL_VERSION): PutU8 w, 2: PutU8 w, 3: PEnd w, a
        a = PBegin(w, PID_VENDORID): PutU8 w, 0: PutU8 w, 0: PEnd w, a
        a = PBegin(w, PID_DOMAIN_ID): PutU32LE w, mDomain: PEnd w, a
        For k = 0 To mIfaceN - 1
            PutLocatorParam w, PID_METATRAFFIC_UNICAST_LOCATOR, mIfaces(k), mMetaPort
        Next
        PutLocatorParam w, PID_METATRAFFIC_MULTICAST_LOCATOR, SPDP_GROUP, mMcastPort
        For k = 0 To mIfaceN - 1
            PutLocatorParam w, PID_DEFAULT_UNICAST_LOCATOR, mIfaces(k), mUserPort
        Next
        a = PBegin(w, PID_PARTICIPANT_LEASE_DURATION): PutU32LE w, LEASE_SEC: PutU32LE w, 0: PEnd w, a
        a = PBegin(w, PID_BUILTIN_ENDPOINT_SET): PutU32LE w, BUILTIN_SET: PEnd w, a
        n = StrToUtf8("enclave=/;", u)
        a = PBegin(w, PID_USER_DATA): PutU32LE w, n: PutRaw w, u, 0, n: PEnd w, a
        a = PBegin(w, PID_ENTITY_NAME): PutCdrString w, mName: PEnd w, a
    End If
    PutSentinel w
    SubEnd w, sm
End Sub

' SEDP: 自分のエンドポイントの告知 (DATA サブメッセージ)
'   0      読み手 sk: mSubTopic(sk) を mSubType(sk) で BEST_EFFORT / VOLATILE (購読の SEDP の SN=sk+1)
'   W_POSE 書き手: mPubTopic を mPubType で RELIABLE / VOLATILE      (発行の SEDP の SN=1)
'   W_DISC 書き手: ros_discovery_info を RELIABLE / TRANSIENT_LOCAL   (発行の SEDP の SN=2)
Private Function BuildEndpointAnn(ByVal kind As Long, Optional ByVal sk As Long = 0) As Byte()
    Dim w As ByteBuf, sm As Long, a As Long, guid As String, tp As String, ty As String
    Dim sn As Long, rel As Long, dur As Long, th As String, u() As Byte, n As Long
    Select Case kind
        Case 0: guid = mPrefix & ReaderEid(sk): tp = mSubTopic(sk): ty = mSubType(sk): sn = sk + 1: rel = 1
        Case W_POSE: guid = mPrefix & EID_MY_WRITER: tp = mPubTopic: ty = mPubType: sn = 1: rel = 2
        Case W_DISC: guid = mPrefix & EID_DISC_WRITER: tp = DISC_TOPIC: ty = DISC_TYPE: sn = 2: rel = 2: dur = 1
        Case Else                                    ' 追加の書き手 k: 発行の SEDP の SN = 2 + k
            guid = mPrefix & XwEid(kind - W_X0): tp = mXwTopic(kind - W_X0): ty = mXwType(kind - W_X0)
            sn = 2 + kind - W_X0: rel = 2: dur = mXwDur(kind - W_X0)
    End Select
    BufInit w
    sm = SubBegin(w, SM_DATA, &H1 Or &H2 Or &H4)           ' E + インラインQoS + データ
    PutU16LE w, 0
    PutU16LE w, 16
    If kind = 0 Then
        PutHex w, EID_SUB_R
        PutHex w, EID_SUB_W
    Else
        PutHex w, EID_PUB_R
        PutHex w, EID_PUB_W
    End If
    PutSN w, sn
    a = PBegin(w, PID_KEY_HASH): PutHex w, guid: PEnd w, a
    PutSentinel w
    PutHex w, "00030000"
    a = PBegin(w, PID_ENDPOINT_GUID): PutHex w, guid: PEnd w, a
    a = PBegin(w, PID_PARTICIPANT_GUID): PutHex w, mPrefix & EID_PARTICIPANT: PEnd w, a
    a = PBegin(w, PID_TOPIC_NAME): PutCdrString w, tp: PEnd w, a
    a = PBegin(w, PID_TYPE_NAME): PutCdrString w, ty: PEnd w, a
    If rel = 2 Then
        ' RELIABLE (2)、max_blocking_time = 0.1 秒
        a = PBegin(w, PID_RELIABILITY): PutU32LE w, 2: PutU32LE w, 0: PutU32LE w, 429496730#: PEnd w, a
    Else
        a = PBegin(w, PID_RELIABILITY): PutU32LE w, 1: PutU32LE w, 0: PutU32LE w, 0: PEnd w, a
    End If
    a = PBegin(w, PID_DURABILITY): PutU32LE w, dur: PEnd w, a     ' 0 = VOLATILE, 1 = TRANSIENT_LOCAL
    ' Lv6: ROS 2 (Iron 以降) と同じく、型ハッシュを USER_DATA に載せる。知らない型なら載せない
    th = TypeHash.TypeHashOf(ty)
    If Len(th) > 0 Then
        n = StrToUtf8("typehash=" & th & ";", u)
        a = PBegin(w, PID_USER_DATA): PutU32LE w, n: PutRaw w, u, 0, n: PEnd w, a
    End If
    ' PID_HISTORY は付けない (マッチングに使われない。Fast DDS は読み損ねると告知ごと捨てる)
    PutSentinel w
    SubEnd w, sm
    BuildEndpointAnn = TrimBuf(w)
End Function

' rmw_dds_common/msg/ParticipantEntitiesInfo (XCDR1 LE)
'   Gid gid                                   char[16]: 参加者の GUID
'   NodeEntitiesInfo[] node_entities_info_seq
'     string node_namespace, string node_name
'     Gid[] reader_gid_seq, Gid[] writer_gid_seq
'   GUID が 16 バイトで文字列は 4 バイト境界に揃えるので、どの位置も 4 の倍数のまま進む
Private Function BuildDiscData() As Byte()
    Dim w As ByteBuf, sm As Long, body As Long, k As Long
    BufInit w, 256
    sm = SubBegin(w, SM_DATA, &H1 Or &H4)
    PutU16LE w, 0
    PutU16LE w, 16
    PutHex w, EID_UNKNOWN
    PutHex w, EID_DISC_WRITER
    PutSN w, 1
    PutHex w, "00010000"                             ' CDR_LE
    body = w.n
    PutHex w, mPrefix & EID_PARTICIPANT
    PutU32LE w, 1                                    ' ノードは1つ
    PutCdrString w, "/": Pad4 w, body
    PutCdrString w, mName: Pad4 w, body
    PutU32LE w, mSubN                                ' 読み手: 購読しているトピックの数だけ
    For k = 0 To mSubN - 1
        PutHex w, mPrefix & ReaderEid(k)
    Next
    PutU32LE w, 1 + mXwN                             ' 書き手: pose と追加の書き手
    PutHex w, mPrefix & EID_MY_WRITER
    For k = 1 To mXwN
        PutHex w, mPrefix & XwEid(k)
    Next
    SubEnd w, sm
    BuildDiscData = TrimBuf(w)
End Function

Private Sub PutHeartbeat(w As ByteBuf, ByVal readerEid As String, ByVal writerEid As String, _
                         ByVal firstSN As Double, ByVal lastSN As Double)
    Dim sm As Long, fl As Long
    fl = &H1
    If lastSN < firstSN Then fl = fl Or &H2      ' 何も持っていないなら返事は不要 (Final)
    sm = SubBegin(w, SM_HEARTBEAT, fl)
    PutHex w, readerEid
    PutHex w, writerEid
    PutSN w, firstSN
    PutSN w, lastSN
    mHbCount = mHbCount + 1
    PutU32LE w, mHbCount
    SubEnd w, sm
End Sub

' 相手 i へ、SEDP の告知 (書き手 writerEid の SN=1) と HEARTBEAT を送る
'   告知は 1 件ずつ別のパケットで送る (まとめて 1.5 KB を超えると、届かない経路がある)
Private Sub SendSedp(ByVal i As Long, ByVal writerEid As String)
    Dim w As ByteBuf, k As Long, a() As Byte
    If writerEid = EID_PUB_W Then
        SendAnnTo i, mPubAnn
        SendAnnTo i, mDiscAnn
        For k = 1 To mXwN
            a = mXwAnn(k)
            SendAnnTo i, a
        Next
    Else
        For k = 0 To mSubN - 1
            a = mSubAnn(k)
            SendAnnTo i, a
        Next
    End If
    BufInit w
    PutHeader w
    PutInfoDst w, mPeerPrefix(i)
    If writerEid = EID_PUB_W Then
        PutHeartbeat w, EID_PUB_R, EID_PUB_W, 1, 2 + mXwN
    Else
        PutHeartbeat w, EID_SUB_R, EID_SUB_W, 1, mSubN
    End If
    SendToPeer i, w
End Sub

Private Sub SendAnnTo(ByVal i As Long, ann() As Byte)
    Dim w As ByteBuf
    BufInit w, 64 + UBound(ann)
    PutHeader w
    PutInfoDst w, mPeerPrefix(i)
    PutInfoTs w
    PutRaw w, ann, 0, UBound(ann) + 1
    SendToPeer i, w
End Sub

Private Sub SendSedpHeartbeats(ByVal i As Long)
    Dim w As ByteBuf
    BufInit w
    PutHeader w
    PutInfoDst w, mPeerPrefix(i)
    PutHeartbeat w, EID_SUB_R, EID_SUB_W, 1, mSubN
    PutHeartbeat w, EID_PUB_R, EID_PUB_W, 1, 2 + mXwN
    SendToPeer i, w
End Sub

' ACKNACK: base から numBits 個を全部「ください」(numBits = 0 なら「全部受け取った」)
Private Sub SendAckNack(ByVal i As Long, ByVal readerEid As String, ByVal writerEid As String, _
                        ByVal base As Double, ByVal numBits As Long)
    Dim w As ByteBuf, sm As Long, j As Long, inWord As Long, fl As Long
    BufInit w
    PutHeader w
    PutInfoDst w, mPeerPrefix(i)
    fl = &H1
    If numBits = 0 Then fl = fl Or &H2
    sm = SubBegin(w, SM_ACKNACK, fl)
    PutHex w, readerEid
    PutHex w, writerEid
    PutSN w, base
    PutU32LE w, numBits
    For j = 0 To (numBits + 31) \ 32 - 1
        inWord = numBits - j * 32
        If inWord >= 32 Then
            PutU32LE w, 4294967295#
        Else
            PutU32LE w, 4294967296# - 2 ^ (32 - inWord)   ' 上位 inWord ビットを立てる
        End If
    Next
    mAckCount = mAckCount + 1
    PutU32LE w, mAckCount
    SubEnd w, sm
    SendToPeer i, w
End Sub

'-----------------------------------------------------------
' 送り出し
'-----------------------------------------------------------
Private Sub SendMulticast(w As ByteBuf)
    Dim k As Long
    For k = 0 To mIfaceN - 1
        If RtpsNet.SetMulticastIf(mMetaSock, mIfaces(k)) Then
            RtpsNet.SendTo mMetaSock, w.b, w.n, SPDP_GROUP, mMcastPort
        End If
    Next
End Sub

Private Sub SendToPeer(ByVal i As Long, w As ByteBuf)
    SendToLocs mPeerLocs(i), w
End Sub

' "ip:port,ip:port" の全部へ送る
Private Sub SendToLocs(ByVal locList As String, w As ByteBuf)
    Dim locs() As String, k As Long, c As Long
    If Len(locList) = 0 Then Exit Sub
    locs = Split(locList, ",")
    For k = 0 To UBound(locs)
        c = InStr(locs(k), ":")
        RtpsNet.SendTo mMetaSock, w.b, w.n, Left$(locs(k), c - 1), CLng(Mid$(locs(k), c + 1))
    Next
End Sub

'-----------------------------------------------------------
' 小物
'-----------------------------------------------------------
Private Function NewPrefix() As String
    Dim k As Long, s As String, c As String
    Randomize
    For k = 1 To 5                                   ' 名札: "EXCEL" / "WORD_" (5文字に満たなければ "_" で埋める)
        c = Mid$(mBrand & "_____", k, 1)
        If Len(s) > 0 Then s = s & "."
        s = s & LCase$(Right$("0" & Hex$(AscW(c) And &HFF), 2))
    Next
    For k = 1 To 7
        s = s & "." & LCase$(Right$("0" & Hex$(Int(Rnd * 256)), 2))
    Next
    NewPrefix = s
End Function

Private Function TrimBuf(w As ByteBuf) As Byte()
    Dim d() As Byte, k As Long
    ReDim d(0 To w.n - 1)
    For k = 0 To w.n - 1
        d(k) = w.b(k)
    Next
    TrimBuf = d
End Function

Private Function DotHex(ByVal h As String) As String
    Dim k As Long, s As String
    For k = 1 To Len(h) - 1 Step 2
        If Len(s) > 0 Then s = s & "."
        s = s & Mid$(h, k, 2)
    Next
    DotHex = s
End Function

' "a.b.c.d:port, SHM:..., [v6]:port" から UDPv4 だけを "ip:port,ip:port" で取り出す
Private Function UdpV4Locators(ByVal s As String) As String
    Dim parts() As String, k As Long, x As String, r As String
    If Len(s) = 0 Then Exit Function
    parts = Split(s, ",")
    For k = 0 To UBound(parts)
        x = Trim$(parts(k))
        If x Like "#*.#*.#*.#*:#*" Then
            If Len(r) > 0 Then r = r & ","
            r = r & x
        End If
    Next
    UdpV4Locators = r
End Function

Private Function PeerIndex(ByVal pfx As String) As Long
    On Error GoTo None
    PeerIndex = mPeerIdx(pfx)
    Exit Function
None:
    PeerIndex = 0
End Function

Private Function ReaderIndex(ByVal guid As String) As Long
    On Error GoTo None
    ReaderIndex = mRdIdx(guid)
    Exit Function
None:
    ReaderIndex = 0
End Function

' マッチした書き手が、自分のどの読み手 (0 から) の相手か。知らない書き手なら -1
Private Function MatchedSub(ByVal guid As String) As Long
    MatchedSub = -1
    On Error Resume Next
    MatchedSub = mWriters(guid) - 1
End Function

' この書き手から、まだ受け取っていない新しい SN か (新しければ覚える)
Private Function FreshSN(ByVal wguid As String, ByVal sn As Double) As Boolean
    Dim i As Long
    On Error Resume Next
    i = mSeenIdx(wguid)
    On Error GoTo 0
    If i = 0 Then
        mSeenN = mSeenN + 1
        ReDim Preserve mSeenSN(1 To mSeenN)
        mSeenIdx.Add mSeenN, wguid
        i = mSeenN
    ElseIf sn <= mSeenSN(i) Then
        Exit Function
    End If
    mSeenSN(i) = sn
    FreshSN = True
End Function

' 追加の書き手 k (1 から) のエンティティ ID: キー k+2、種類 03 (キーなしの DataWriter)
Private Function XwEid(ByVal k As Long) As String
    XwEid = "0000" & Right$("0" & Hex$(k + 2), 2) & Right$(EID_MY_WRITER, 2)
End Function

' 追加の書き手 k の履歴にある最初の番号
Private Function XFirst(ByVal k As Long) As Double
    XFirst = mXwSN(k) - XHIST + 1
    If XFirst < 1 Then XFirst = 1
End Function

' 追加の書き手 k のサンプルを、マッチしている読み手の参加者ごとに 1 回ずつ送る
Private Sub SendXToReaders(ByVal k As Long, ByVal sub_ As Variant)
    Dim i As Long, w As ByteBuf, done As New Collection, d() As Byte, seen As Boolean
    d = sub_
    For i = 1 To mRdN
        If mRdAlive(i) And mRdW(i) = W_X0 + k Then
            seen = False
            On Error Resume Next
            seen = (done(mRdPrefix(i)) = 1)
            On Error GoTo 0
            If Not seen Then
                done.Add 1, mRdPrefix(i)
                BufInit w, 256 + UBound(d)
                PutHeader w
                PutInfoDst w, mRdPrefix(i)
                PutInfoTs w
                PutRaw w, d, 0, UBound(d) + 1
                PutHeartbeat w, mRdEid(i), XwEid(k), XFirst(k), mXwSN(k)
                SendToLocs mRdLocs(i), w
            End If
        End If
    Next
End Sub

' TRANSIENT_LOCAL: 新しい読み手 r に、履歴を全部渡す
Private Sub SendXHistTo(ByVal r As Long, ByVal k As Long)
    Dim w As ByteBuf, sn As Double, slot As Long, d() As Byte
    For sn = XFirst(k) To mXwSN(k)
        slot = sn Mod XHIST
        If mXwHistSN(k, slot) = sn Then
            d = mXwHist(k, slot)
            SendXSampleTo r, d
        End If
    Next
    BufInit w, 128
    PutHeader w
    PutInfoDst w, mRdPrefix(r)
    PutHeartbeat w, mRdEid(r), XwEid(k), XFirst(k), mXwSN(k)
    SendToLocs mRdLocs(r), w
End Sub

' 履歴のサンプル 1 件を、読み手 r だけに送る (1 件 1 パケット)
Private Sub SendXSampleTo(ByVal r As Long, d() As Byte)
    Dim w As ByteBuf
    BufInit w, 64 + UBound(d)
    PutHeader w
    PutInfoDst w, mRdPrefix(r)
    PutInfoTs w
    PutRaw w, d, 0, UBound(d) + 1
    SendToLocs mRdLocs(r), w
End Sub

' 追加の書き手 k への ACKNACK: 履歴にあれば再送、もう無ければ GAP
Private Sub OnXAckNack(ByVal src As String, ev As RtpsEvent, ByVal k As Long)
    Dim r As Long, w As ByteBuf, b As Long, sn As Double, slot As Long, d() As Byte
    Dim first As Double, any_ As Boolean, sm As Long
    r = ReaderIndex(src & "." & DotHex(ev.ReaderId))
    If r = 0 Then Exit Sub
    If mRdW(r) <> W_X0 + k Then Exit Sub
    If ev.NumBits = 0 Then Exit Sub
    first = XFirst(k)
    BufInit w, 1024
    PutHeader w
    PutInfoDst w, mRdPrefix(r)
    PutInfoTs w
    If ev.First < first Then
        sm = SubBegin(w, SM_GAP, &H1)
        PutHex w, mRdEid(r)
        PutHex w, XwEid(k)
        PutSN w, ev.First
        PutSN w, first
        PutU32LE w, 0
        SubEnd w, sm
        any_ = True
    End If
    For b = 0 To ev.NumBits - 1
        If RtpsParse.SnBit(ev, b) Then
            sn = ev.First + b
            If sn >= first And sn <= mXwSN(k) Then
                slot = sn Mod XHIST
                If mXwHistSN(k, slot) = sn Then
                    d = mXwHist(k, slot)
                    SendXSampleTo r, d
                    mResent = mResent + 1
                    any_ = True
                End If
            End If
        End If
    Next
    If any_ Then
        PutHeartbeat w, mRdEid(r), XwEid(k), first, mXwSN(k)
        SendToLocs mRdLocs(r), w
    End If
End Sub

Private Sub CopyBytes(src() As Byte, ByVal at As Long, dst() As Byte, ByVal n As Long)
    Dim i As Long
    For i = 0 To n - 1
        dst(i) = src(at + i)
    Next
End Sub

' 読み手 k (0 から) のエンティティ ID: キー k+1、種類 04 (キーなしの DataReader)。0 番は EID_MY_READER と同じ
Private Function ReaderEid(ByVal k As Long) As String
    ReaderEid = "0000" & Right$("0" & Hex$(k + 1), 2) & Right$(EID_MY_READER, 2)
End Function

Private Function Tracker(ByVal pfx As String, ByVal writerEid As String) As Long
    Dim key As String
    key = pfx & "|" & writerEid
    On Error GoTo NewOne
    Tracker = mTrkIdx(key)
    Exit Function
NewOne:
    mTrkN = mTrkN + 1
    ReDim Preserve mTrkNext(1 To mTrkN)
    mTrkNext(mTrkN) = 1
    mTrkIdx.Add mTrkN, key
    Tracker = mTrkN
End Function
