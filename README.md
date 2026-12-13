# 【ROS2/VBA】Wordで始めるROS 2

Word 文書がそのまま ROS 2 のノードになります。DDS/RTPS は VBA だけで書いてあり、Python・アドイン・DLL は使いません（Windows 標準の ws2_32 / kernel32 / user32 だけを呼びます）。

- `ros2 run turtlesim turtle_teleop_key` で亀を動かすと、**原稿用紙の上の亀**が動きます
- 亀の姿勢を `/turtle1/pose` で発行します（RELIABLE、再送あり）
- `ros2 node list` に `/word` と出ます
- ROS 2 の型ハッシュ (RIHS01) も VBA の SHA-256 で計算し、相手の型と一致すれば緑で示します

[ROS2Excel](https://github.com/Ryujiyasu/ROS2Excel)（【ROS2/VBA】Excelで始めるROS 2）の続編です。DDS の中身は Excel 版と同じファイルで、表示だけが Word 用です。

## 原稿用紙の亀

方眼紙は図形でも画像でもなく、**文字**でできています。

- レイアウト用の表の左のセルに、全角スペースを 20 行 × 20 文字（原稿用紙と同じ 400 字）並べてあります
- フォントは ＭＳ ゴシック 16.5pt、行送りを 16.5pt に固定しているので、1 文字が正方形の 1 マスになります
- 亀は顔文字風に数マスを使います。向きに合わせて `（亀）＞` `＜（亀）`、上向きは `（亀）` の上に `∧`、下向きは下に `∨` です
- 軌跡は、亀の向きに合わせた線の文字 `─` `│` `／` `＼` です。円を描くと八角形のアスキーアートになります
- 網掛けや図形は使っていません。亀が通り過ぎたマスは、覚えておいた軌跡の文字に戻します
- どのマスも 1 文字で、書き換えても長さが変わらないので、マスの位置は「セルの先頭 + 行 × 21 + 列」で計算できます（21 = 20 文字 + 段落記号）

## Word の部品の使い方

| Excel 版 | Word 版 |
|---|---|
| シートの方眼紙 (セルの色) | 表のセルに並べた全角スペース (亀と軌跡も文字) |
| フォームのボタン | `MACROBUTTON` フィールド（ダブルクリックで実行） |
| 設定シートのセル | コンテンツコントロール（タグ `cfg_domain` など） |
| 参加者・エンドポイントのシート | 表（代替テキストのタイトル `participants` / `endpoints` で探す） |
| 名前にハンドルを控える | 文書変数 (`Document.Variables`) に控える |
| `Application.OnTime` は使わない | 同じく user32 の `SetTimer` + `AddressOf` で 50ms ごとに受信 |

## 使い方

1. `ROS2Word.docm` を開いて、マクロを有効にする
2. 設定の表（黄色の欄）を必要なら書き換える（ドメインID・ノード名など）
3. ［受信開始］をダブルクリック
4. ROS 2 側で `ros2 run turtlesim turtle_teleop_key`

受信中は VBA エディタでコードを書き換えないでください。タイマーのコールバック先が消えて Word ごと落ちます。先に［停止］をダブルクリックします。

WSL2 の ROS 2 と通信するときの設定（mirrored ネットワーク、`ROS_STATIC_PEERS=127.0.0.1`）は Excel 版の README を参照してください。

## ビルド

```powershell
.\build.ps1          # src/*.bas から ROS2Word.docm を作る
.\build.ps1 -Show    # Word を表示したまま作る (VBA のエラーダイアログが見える)
```

Word の「トラスト センター → マクロの設定 → VBA プロジェクト オブジェクト モデルへのアクセスを信頼する」が必要です。

## 構成

```
src/
  RtpsBytes.bas  RtpsNet.bas  RtpsParse.bas  RtpsNode.bas  Sha256.bas  TypeHash.bas
                 ← DDS/RTPS 本体。ROS2Excel/src と同じファイル (StartNode の最後の引数で GUID の名札 "WORD_" を渡す)
  Turtle.bas     原稿用紙の turtlesim
  WordView.bas   表・コンテンツコントロール・MACROBUTTON、文書の組み立て (SetupDocument)
  WordApp.bas    受信ループ・開始/停止
tools/
  e2e_test.ps1   WSL の ROS 2 と通信させて、表の中身と方眼紙の画像を出す
  ros2_echo.sh / pose_listener.py   cmd_vel で円を描かせながら pose を受信 (WSL 内で実行。2 つ目の引数で angular.z を変えられる)
  make_gif.ps1   Word を表示して WSL の ROS 2 で動かし、原稿用紙の GIF を作る
  ros2_graph.sh  ros2 node list / node info / topic info -v (WSL 内で実行)
```

## 動作確認

WSL2 の ROS 2 (Fast DDS) と通信させた結果です (`tools/e2e_test.ps1`)。

- `ros2 node list` に `/word`、`ros2 node info /word` に `/turtle1/cmd_vel` (購読) と `/turtle1/pose` (発行)
- `ros2 topic info -v /turtle1/pose` に Word が計算した型ハッシュ `RIHS01_37b07ace…09c8`
- cmd_vel を 26 秒で約 340 件受信し、pose を約 100 件届けた (20×20 マス、angular.z = 0.45 のとき。Word は 1 回の書き換えが重いので、Excel 版よりタイマーの回る回数が少ない)

![原稿用紙の亀](docs/word_turtle.gif)

## 実装メモ (Word でつまずいたところ)

- **Word の表は書くのが遅い**: セルに文字を書く・網掛けを付ける・行を足すのは、1 回で数ミリ秒～百ミリ秒かかります (Word が表示されているとさらに遅い)。最初は受信のたびに表を書き換えていたので、SEDP がまとめて 20 個届くと Word が 1 分止まり、その間の HEARTBEAT に答えられずに pose の相手が見つかりませんでした。今は受信処理ではメモリ上の表 (モデル) だけを書き換え、Word の表へは `FlushView` がタイマー 1 回につき 0.1 秒までの範囲で少しずつ書き写します
- **cmd_vel のたびに描かない**: cmd_vel は 10Hz で届きます。届くたびに亀を描き直して表示欄を書き換えると、1 件 300ms かかって受信が溜まり、溜まった分をまとめて処理してさらに遅れる、という悪循環になりました。描くのはタイマー 1 回につき 1 度 (`TurtleRender`)、数字の表示は 0.2 秒に 1 度です
- **元に戻すの履歴**: Word は書き換えのたびに「元に戻す」の記録を積み、積もるほど書き換えが遅くなります。タイマーのたびに `UndoClear` で捨てています
- **表の行を足すと色が移る**: `Rows.Add` の新しい行は直前の行の書式 (網掛け・文字色) を引き継ぐので、足した直後に行ごと塗り直しています (セルごとに直すと遅い)
- **閉じる処理で文書に触らない**: `Document_Close` (や `AutoClose`) で状態欄に書き込むと、閉じかけの文書に書くことになって Word が返ってこなくなりました。`AutoClose` ではタイマーとソケットの片付けだけをします
- **`Timer` は 0 時に戻る**: 試験用の `ListenFor` が `Timer` で経過時間を測っていたため、日付をまたぐと終わらなくなりました。`GetTickCount64` に変えています (Excel 版も同じ修正)

PowerShell から Word を COM で操作するときの罠 (ビルド・試験スクリプト):

- **`Join-Path` の戻り値をそのまま渡すと固まる**: `SaveAs2` や `Documents.Open` のファイル名は Variant の参照渡しで、PowerShell の包み (PSObject) がかかった文字列を渡すと、Word がエラーも出さずに戻ってこなくなりました。`[string]` を付けて渡します (Excel の `SaveAs` は平気でした)
- **`Application.Run` の引数は `[ref]`**: Word の `Run` はマクロへの引数を参照渡しで受けるので、`$wd.Run('ListenForReport', [ref]$sec)` と書きます。`Quit` も同様で、引数なしの `$wd.Quit()` にしています
- **OneDrive の中のファイルを開かない**: ビルド直後は OneDrive が同期中で、非表示の Word が開けずに (見えないダイアログで) 止まることがありました。試験では TEMP にコピーしてから開きます
- **非表示の Word のダイアログは見えない**: 止まったら `build.ps1 -Show` のように Word を表示して確かめます
- **日本語の文書の格子**: 既定の「文字数と行数を指定する」の格子が効いていると、行送りが格子に吸着して正方形になりません。`PageSetup.LayoutMode = wdLayoutModeDefault` と `DisableLineHeightGrid` で外しています
