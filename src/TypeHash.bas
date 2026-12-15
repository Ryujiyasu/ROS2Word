Attribute VB_Name = "TypeHash"
Option Explicit
'===========================================================
' TypeHash: ROS 2 の型ハッシュ RIHS01 を求める (Lv6)
'
'  ROS 2 (Iron 以降) は SEDP の USER_DATA に "typehash=RIHS01_<64桁>;" を載せる。
'  中身は、型記述 (フィールド名と型の一覧。入れ子の型の記述も添える) を
'  決まった書式の JSON にして、その UTF-8 の SHA-256 を取ったもの。
'  rosidl_generator_type_description の calculate_type_hash と同じ書式:
'    - 区切りは ", " と ": " (Python の json.dumps(separators=(', ', ': ')))
'    - default_value は除く
'    - referenced_type_descriptions は型名の順
'
'  フィールドの型番号 (type_description_interfaces/msg/FieldType)
'    1 入れ子   10 float32   11 float64   17 文字列   21 上限つき文字列
'    +48 固定長配列   +96 上限つきシーケンス   +144 シーケンス
'===========================================================

Private Const RIHS01 As String = "RIHS01_"
Private mCache As Collection             ' DDS の型名 → ハッシュ ("-" = 知らない型)

' .msg を1行ずつ書き写した表: 「名前:型番号[:capacity[:string_capacity[:入れ子の型]]]」をカンマで並べる
Private Function MsgSpec(ByVal rosType As String) As String
    Select Case rosType
        Case "geometry_msgs/msg/Twist"
            MsgSpec = "linear:1:0:0:geometry_msgs/msg/Vector3,angular:1:0:0:geometry_msgs/msg/Vector3"
        Case "geometry_msgs/msg/Vector3"
            MsgSpec = "x:11,y:11,z:11"
        Case "turtlesim_msgs/msg/Pose", "turtlesim/msg/Pose"
            MsgSpec = "x:10,y:10,theta:10,linear_velocity:10,angular_velocity:10"
        Case "std_msgs/msg/String"
            MsgSpec = "data:17"                                      ' string (上限なし)
        Case "rmw_dds_common/msg/Gid"
            MsgSpec = "data:51:16"                                   ' char[16]
        Case "rmw_dds_common/msg/NodeEntitiesInfo"
            MsgSpec = "node_namespace:21:0:256,node_name:21:0:256," & _
                      "reader_gid_seq:145:0:0:rmw_dds_common/msg/Gid," & _
                      "writer_gid_seq:145:0:0:rmw_dds_common/msg/Gid"
        Case "rmw_dds_common/msg/ParticipantEntitiesInfo"
            MsgSpec = "gid:1:0:0:rmw_dds_common/msg/Gid," & _
                      "node_entities_info_seq:145:0:0:rmw_dds_common/msg/NodeEntitiesInfo"
        Case Else
            MsgSpec = "?"                                            ' 知らない型
    End Select
End Function

' DDS の型名 → ROS の型名  "geometry_msgs::msg::dds_::Twist_" → "geometry_msgs/msg/Twist"
Public Function RosTypeName(ByVal ddsType As String) As String
    Dim s As String
    s = Replace(ddsType, "::dds_::", "::")
    If Right$(s, 1) = "_" Then s = Left$(s, Len(s) - 1)
    RosTypeName = Replace(s, "::", "/")
End Function

' DDS の型名から "RIHS01_..."。知らない型なら空
Public Function TypeHashOf(ByVal ddsType As String) As String
    Dim js As String, h As String
    If mCache Is Nothing Then Set mCache = New Collection
    On Error Resume Next
    h = mCache(ddsType)                              ' 1回計算したら覚えておく
    On Error GoTo 0
    If Len(h) = 0 Then
        js = TypeJson(RosTypeName(ddsType))
        If Len(js) > 0 Then h = RIHS01 & Sha256.Sha256Text(js) Else h = "-"
        mCache.Add h, ddsType
    End If
    If h <> "-" Then TypeHashOf = h
End Function

' ハッシュを取る JSON そのもの (記事用に表示もできるよう Public)
Public Function TypeJson(ByVal rosType As String) As String
    Dim refs As New Collection, names() As String, k As Long, s As String
    If MsgSpec(rosType) = "?" Then Exit Function
    If Not CollectRefs(rosType, refs) Then Exit Function

    ' 参照している型を型名の順に並べる (数個なので挿入ソート)
    If refs.Count > 0 Then
        ReDim names(1 To refs.Count)
        For k = 1 To refs.Count
            names(k) = refs(k)
        Next
        SortStrings names
    End If

    s = "{""type_description"": " & DescJson(rosType) & ", ""referenced_type_descriptions"": ["
    For k = 1 To refs.Count
        If k > 1 Then s = s & ", "
        s = s & DescJson(names(k))
    Next
    TypeJson = s & "]}"
End Function

' 入れ子の型をたどって集める (同じ型は1回だけ)
Private Function CollectRefs(ByVal rosType As String, refs As Collection) As Boolean
    Dim fields() As String, k As Long, nested As String, seen As Boolean
    fields = Split(MsgSpec(rosType), ",")
    For k = 0 To UBound(fields)
        nested = FieldPart(fields(k), 4)
        If Len(nested) > 0 Then
            If MsgSpec(nested) = "?" Then Exit Function          ' 記述を知らない型が混じる
            seen = False
            On Error Resume Next
            seen = (refs(nested) = nested)
            On Error GoTo 0
            If Not seen Then
                refs.Add nested, nested
                If Not CollectRefs(nested, refs) Then Exit Function
            End If
        End If
    Next
    CollectRefs = True
End Function

Private Function DescJson(ByVal rosType As String) As String
    Dim fields() As String, k As Long, s As String, f As String
    fields = Split(MsgSpec(rosType), ",")
    s = "{""type_name"": """ & rosType & """, ""fields"": ["
    For k = 0 To UBound(fields)
        f = fields(k)
        If k > 0 Then s = s & ", "
        s = s & "{""name"": """ & FieldPart(f, 0) & """, ""type"": {" & _
                """type_id"": " & NumPart(f, 1) & ", " & _
                """capacity"": " & NumPart(f, 2) & ", " & _
                """string_capacity"": " & NumPart(f, 3) & ", " & _
                """nested_type_name"": """ & FieldPart(f, 4) & """}}"
    Next
    DescJson = s & "]}"
End Function

Private Function FieldPart(ByVal f As String, ByVal i As Long) As String
    Dim p() As String
    p = Split(f, ":")
    If i <= UBound(p) Then FieldPart = p(i)
End Function

Private Function NumPart(ByVal f As String, ByVal i As Long) As String
    NumPart = FieldPart(f, i)
    If Len(NumPart) = 0 Then NumPart = "0"
End Function

' Python の sorted() と同じく、文字コード順 (大文字小文字を区別) に並べる
Private Sub SortStrings(a() As String)
    Dim i As Long, j As Long, t As String
    For i = LBound(a) + 1 To UBound(a)
        t = a(i)
        j = i - 1
        Do While j >= LBound(a)
            If StrComp(a(j), t, vbBinaryCompare) <= 0 Then Exit Do
            a(j + 1) = a(j)
            j = j - 1
        Loop
        a(j + 1) = t
    Next
End Sub

'-----------------------------------------------------------
' 自己テスト (tools/timer_test.ps1 などから Application.Run で呼ぶ)
'   SHA-256 の公式テストベクトルと、ROS 2 が配布している .json の型ハッシュと照合する
'-----------------------------------------------------------
Public Function TypeHashSelfTest() As String
    Dim r As String
    r = Check("sha256(abc)", Sha256.Sha256Text("abc"), _
              "ba7816bf8f01cfea414140de5dae2223b00361a396177a9cb410ff61f20015ad")
    r = r & Check("sha256('')", Sha256.Sha256Text(""), _
              "e3b0c44298fc1c149afbf4c8996fb92427ae41e4649b934ca495991b7852b855")
    r = r & Check("sha256(448bit)", Sha256.Sha256Text("abcdbcdecdefdefgefghfghighijhijkijkljklmklmnlmnomnopnopq"), _
              "248d6a61d20638b8e5c026930c3e6039a33ce45964ff2167f6ecedd419db06c1")
    r = r & Check("Twist", TypeHashOf("geometry_msgs::msg::dds_::Twist_"), _
              "RIHS01_9c45bf16fe0983d80e3cfe750d6835843d265a9a6c46bd2e609fcddde6fb8d2a")
    r = r & Check("Vector3", TypeHashOf("geometry_msgs::msg::dds_::Vector3_"), _
              "RIHS01_cc12fe83e4c02719f1ce8070bfd14aecd40f75a96696a67a2a1f37f7dbb0765d")
    r = r & Check("Pose", TypeHashOf("turtlesim_msgs::msg::dds_::Pose_"), _
              "RIHS01_37b07ace09a0ed2c5b774b1410dec972dfd1d292de5656ebc2b075ac646e09c8")
    r = r & Check("ParticipantEntitiesInfo", TypeHashOf("rmw_dds_common::msg::dds_::ParticipantEntitiesInfo_"), _
              "RIHS01_91a0593bacdcc50ea9bdcf849a938b128412cc1ea821245c663bcd26f83c295e")
    r = r & Check("String", TypeHashOf("std_msgs::msg::dds_::String_"), _
              "RIHS01_df668c740482bbd48fb39d76a70dfd4bd59db1288021743503259e948f6b1a18")
    TypeHashSelfTest = r
End Function

Private Function Check(ByVal label As String, ByVal got As String, ByVal want As String) As String
    If got = want Then
        Check = "OK " & label & vbLf
    Else
        Check = "NG " & label & " got=" & got & vbLf
    End If
End Function
