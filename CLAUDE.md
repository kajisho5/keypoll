# keypoll の作業の決まり

無線キーパッドの投票ソフト PowerCom Elite（Windows 7 時代の物）を、Windows 11 で動くように作り直すリポ。

## 最初に読む物

- `docs/design.md`：詳細設計書
- `DESIGN.md`：画面の決まり（色、書体、状態の見せ方）
- この下の「今の状態と次にやること」

## 守ること

- 報告と画面と文書は、分かりやすい日本語で書く。「版」は使わず「バージョン」と書く。
- サンプルやテストのデータに実在の名前（人、会社、会場）を使わない。架空の名前にする。
- メーカーの通信部品（SunVote.dll など）は、リポにも配布物にも入れない。
- エラーを握りつぶさない。テストを通すためだけのごまかしをしない。
- 確認したことと、未確認のことを分けて報告する。
- コミットの作者メールは `info@seventh-well.com`。
- main への取り込みは、自動ビルドが通ってからなら確認なしで行ってよい。
- リリースは、`Directory.Build.props` のバージョンを上げて main に入れると自動で出る。

## 作る・試す

```
dotnet test tests/Keypoll.Core.Tests
dotnet build src/Keypoll.Receiver -c Release
dotnet build src/Keypoll.PowerPointAddIn -c Release
dotnet build tests/Keypoll.PowerPointAddIn.Tests -c Release
```

- 受信機アプリ（WPF）は Linux でもビルドだけはできる。動かして見た目を確かめるのは、GitHub の自動ビルド（Windows）が撮る画像で行う（`screenshots` という成果物）。
- 画面の撮影は `keypoll.exe --screenshot 画像.png --scenario alert --count 1000` の形。場面は `alert` `normal` `checking` `idle` `settings`。
- `tests/Keypoll.PowerPointAddIn.Tests` は .NET Framework なので、Linux ではビルドだけ。実行は自動ビルド（Windows）で行う。PowerPoint の代わりの入れ物（`FakePowerPoint.cs`）と、本物の `keypoll.exe`（練習モード）につないで動かす。
- 自動ビルドは `keypoll.exe --install-addin` と `--remove-addin` で、アドインの登録も確かめている（64ビットと32ビットの両方から呼び出す）。
- アドインの登録は利用者ごと（HKCU）。Windows は、管理者の権限で動くソフトには利用者ごとの登録を使わせない（呼び出すと 0x80070002 になる）。自動ビルドは管理者の権限で動くので、呼び出しの確認だけは、管理者ではない利用者を作ってその利用者で行っている。「管理者として実行」した PowerPoint にはアドインは出ない。

## 作り

| 場所 | 中身 | 土台 |
| --- | --- | --- |
| `src/Keypoll.Core` | 判定、ケース集計、投票の集計、通信の窓口、名簿、練習用の機器、アドインの登録内容 | .NET 10 |
| `src/Keypoll.Receiver` | 受信機アプリ（機器チェックの画面）。32ビット | .NET 10、WPF |
| `src/Keypoll.PowerPointAddIn` | パワポ用アドイン | .NET Framework 4.8 |
| `tests/Keypoll.Core.Tests` | Core のテストと、アドインのうち PowerPoint に触らない計算のテスト | xUnit |
| `tests/Keypoll.PowerPointAddIn.Tests` | アドインを通しで動かすテスト（Windows だけ） | xUnit、.NET Framework 4.8 |

- 受信機アプリが32ビットなのは、メーカーの通信部品が32ビット専用のため。
- アドインが .NET Framework なのは、PowerPoint に読み込まれる部品はそれでしか作れないため。Core（.NET 10）は参照できないので、通信は `LinkPipe.cs` に、質問の設定は `QuestionSpec.cs` に別に書いてある。食い違いは `AddInSharedTests.cs` が見つける。
- 2つのソフトの間は、名前付きパイプ `keypoll-link` で、1行に JSON を1つ送り合う。頼みごとは `status` `start` `close` `tally` の4種類。`start` の `join`（同じ質問が受付中ならやり直さない）と、`close` `tally` の `questionId`（質問の名指し）は、2台の PC から使うための物。
- ほかの PC のアドインからは TCP（標準のポート 47611）で同じ JSON を送る。つながると受信機アプリが1回きりの合図を送り、アドインは「JSON」と「合言葉で作った確かめの値（HMAC-SHA256）」を1行ずつ返す。1回の頼みごとごとにつなぎ直す。受信機アプリ側は `src/Keypoll.Core/LanLink.cs`、アドイン側は `LinkSettings.cs`（決まり）と `LinkPipe.cs`（通信）。食い違いは `LanLinkTests.cs` が見つける。
- アドインの「つなぐ先」と役目は `%APPDATA%\keypoll\addin-settings.txt` に保存する。バックアップ（見るだけ）は `start` も `close` も送らず、`status` と名指しの `tally` だけを使う。
- `keypoll.exe --lan-port 番号 --lan-key 合言葉` で、保存した設定を変えずに、その起動だけ LAN の窓口を開く（自動ビルドの中の確認用）。
- アドインは PowerPoint を `dynamic` で操作し、Office の部品は参照しない。使う機能の名前と番号は Microsoft の定義（NuGet の `Microsoft.Office.Interop.PowerPoint`、`MicrosoftOfficeCore`、`Microsoft.VisualStudio.Interop`）で確かめてある。新しい機能を使うときは、`FakePowerPoint.cs` にも同じ名前で足す。
- アドインのファイル：`Connect.cs`（本体）、`Ribbon.cs`（タブの定義）、`QuestionSpec.cs`（スライドのタグ）、`BarStyle.cs`（棒のデザイン、色、答えの名前の読み取り）、`BarLayout.cs`（結果の置き場所）、`CountBox.cs`（発表者画面の回答数）、`LinkPipe.cs`（通信）。
- 旧ソフトの利用許諾は、逆コンパイルと解析を「書面の同意なし」では禁じている。利用者から「販売元の会社はもう無い」と聞き、利用者の判断で、旧ソフトのプログラム（.NET の部分）を読んで通信部品の呼び方を確かめた（2026-12-12）。読んだ中身はリポに入れない。分かった事実（設定の値、読み方）だけを使う。
- キーパッドが送る内容を集計が読める形にそろえる処理は `src/Keypoll.Core/VendorKeyValue.cs`。
- 通信部品の調べ書きは `src/Keypoll.Receiver/VendorReport.cs`（`keypoll.exe --vendor-report フォルダ 部品 書き出し先` でも動く）。つなぎ方の番号とアドレスの確かめは `src/Keypoll.Core/ReceiverConnection.cs`。
- アドインを入れる処理は `src/Keypoll.Receiver/AddInInstaller.cs`。DLL を `%APPDATA%\keypoll\addin` に写し、利用者ごとのレジストリ（HKCU）に書く。

## 今の状態と次にやること（2026-12-13 時点）

### できていること

- 機器チェックの画面：練習モード（架空のデータ）で動く。
- 受信機アプリの中で、アドインからの頼みごとを受ける窓口が動く。練習モードでは架空の投票が集計に入る。
- パワポ用アドイン：
  - タブ「keypoll」：受信機アプリの状態、質問の種類と選択肢の数、「このスライドを質問にする」「質問をやめる」「結果スライドを後ろに追加」「受付開始」「締切」。
  - スライドショーの質問スライドで、送りのボタンを1回押すと受付開始、もう1回押すと締切と結果表示（旧ソフトと同じく、質問スライドの答えの下に棒が出る）。仕組みは、見えない目印の図形2つに付けたクリックのアニメーションと、PowerPoint の出来事 2019（`SlideShowNextClick`）。バージョン 0.5.0 までに作った質問スライド（目印が無い）は、入ると受付開始、出ると締切のまま。
  - 結果スライドに入ると締め切って、結果を図形で描く（数字入力は平均・最小・最大、出席確認は人数）。数字入力と出席確認の結果は、結果スライドにだけ出る。
  - 選ぶ質問の結果は、答えの名前の下に横棒、棒のすぐ右に割合。いちばん多い答えがいちばん長い。7つ以上は2列。台数と票数は出さない。答えの名前は質問スライドの本文から読む。
  - 棒のデザインは15種類（タブの「棒のデザイン」）。標準は旧ソフトに寄せた「答えごとに色・立体」で、質問スライドの上の割合は赤。色は、見本の棒を PowerPoint の塗りつぶしで変えると覚える。決めた形は `docs/design.md` の「結果の見せ方」。
  - 受付中は 0.4 秒ごとに集計を取る。画面が2枚のときだけ、発表者側の画面に回答数を出す。
  - 受信機アプリの「設定」に「PowerPoint にアドインを入れる」「アドインを外す」。
- 結果の保存、正解、制限時間（バージョン 0.10.0）：
  - 受信機アプリの「投票の結果を書き出す」（まとめと、1台ずつの回答の CSV。`src/Keypoll.Core/PollExport.cs`）。届いた入力は1件ずつ `%APPDATA%\keypoll\votes` にも残す（`src/Keypoll.Receiver/VoteJournal.cs`）。
  - タブに「正解」（1つ選ぶ質問だけ。タグ `KEYPOLL_CORRECT`）、「制限時間」（タグ `KEYPOLL_TIME`）、「受信機アプリを起動」（`ReceiverLauncher.cs`。場所は `%APPDATA%\keypoll\addin\receiver-path.txt`）。
  - 制限時間は受信機アプリが数える（`PollHost`）。時間を過ぎた入力は受け付けず、次の頼みごとのときに締め切る。返事の `secondsLeft` を、アドインがスライドの右下（印 `KEYPOLL_TIMER`）に出す。
  - `PollHost` は、機器への指図（受付開始、停止）を集計の鍵（`_gate`）を持たずに行う。機器は画面のスレッドで動き、キーパッドの入力も同じスレッドから `Submit` に来るので、鍵を持ったまま待つと固まる。ここを変えるときは `PollHostTimingTests` を見る。
- サーバー PC・メイン PC・バックアップ PC の3台構成（バージョン 0.9.0）：受信機アプリの「設定」に「LAN の窓口を開く」、ポート番号、合言葉。アドインのタブに「つなぐ先」（この PC／サーバー PC、アドレス、合言葉、この PC の役目）。バックアップは見るだけで、メインが締め切るまで結果を描き直し続ける。役目を「メイン」に替えると操作を引き継げる。
- 自動ビルド（Windows）で確かめてあること（LAN は、1台の中の自分あての通信で、アドイン2つを動かして確かめている）：アドインと本物の受信機アプリ（練習モード）の間の通信、質問から結果までの流れ（PowerPoint は代わりの入れ物）、アドインの登録と呼び出し（64ビットと32ビット）。

### 次にやること

1. 利用者に本物の PowerPoint で試してもらい、`addin-error.txt` と気づいた点をもらって直す。
2. 設計書にあって、まだ無い物：円グラフ（利用者の指定は横棒なので後回し）、Excel 形式での書き出し、複数選ぶ質問の正解、質問ごとの「手動で受付を始める」指定、旧ソフトで作ったパワポの取り込み（旧ソフトのタグ `ANSWERTYPE` `CORRECTITEM` `COUNTDOWN` などを読む）。
3. 実機での確かめ（LAN 接続、機器チェック、投票の受け取り）。利用者に Windows 10 / 11 の PC で試してもらい、記録ファイルをもらって直す。通信部品の定義は旧ソフトのインストーラー（利用者から受け取った物）の `Interop.SunVote.dll` の宣言から読んだ。設定の値と読み方は旧ソフトのプログラムで確かめた。

### 未確認のこと

- PC をまたいだ LAN での動作（サーバー PC とメイン・バックアップの間）。Windows のファイアウォールが窓口を止めないか、許可の聞かれ方、管理者の権限が要るかも未確認。1台の中の自分あての通信でしか確かめていない。
- 2台の PowerPoint のページ送りを利用者がどうそろえているか（1つのクリッカーで両方か、別々か）は聞けていない。バックアップは自分の送りのボタンで進む作りにしてある。

- 送りのボタンで受付開始と結果表示に進む動き（出来事 2019 が目印のアニメーションで届くか、前に戻ったときの数え方）と、答えの行の場所の読み取り（`Paragraphs().BoundTop` などが行間や箇条書きの記号をどう含むか）。代わりの入れ物でしか確かめていない。
- 残り時間の表示（スライドショー中に 1 秒ごとに文字を書き換える）が、本物の PowerPoint で映るか、ちらつかないか、右下の置き場所が利用者のスライドに重ならないか。代わりの入れ物でしか確かめていない。
- 「受信機アプリを起動」は、自動ビルドでは場所を直に渡して確かめた。入れる処理が書き残したファイルから読む道は、通しでは確かめていない。
- 答えを1つずつ別の文字の枠に書いたスライドには、まだ対応していない（1つの枠に1行ずつ書く形だけ）。
- 棒のデザイン15種類の、本物の PowerPoint での見え方（グラデーションの向き、しま模様、影、斜めカットの形）と、塗りつぶしで変えた色を覚える動き。代わりの入れ物でしか確かめていない。
- 本物の PowerPoint での動作すべて。自動ビルドの環境には PowerPoint が無い。とくに：タブが出るか、スライドショーの出来事（開始 2011、ページ送り 2013、終了 2014、スライドの選び直し 2016）が届くか、スライドショー中に描いた図形がすぐ映るか、前のスライドに戻ったときにも出来事が届くか、発表者ツールと回答数の表示の重なり。
- ダウンロードした zip から入れたアドインが、Windows の「インターネットから取得」の印で止められないか（写しを作り直して印を外す作りにはしてある）。
- 利用者名に日本語や空白がある PC での、アドインの読み込み。
- 実機の受信機との通信すべて（`SunVoteDevice.cs`、`VendorLibrary.cs`）。こちらに Windows と受信機が無いため、一度も動かしていない。
- 実機での投票の受け取り（バージョン 0.8.0）。選ぶ質問は `Choices`、数字入力は `Number`、出席確認は `SignIn` を使い、`Start()` `Stop()` と出来事 `KeyStatus`（番号 201）でやり取りする。設定の値は旧ソフトと同じ（1つ選ぶ：`Choices` に `OptionsMode=1`（数字）`ModifyMode=1` `LessEnabled=0` `Options=選択肢の数` `OptionalN=1` `StartMode=1`。複数選ぶと数字入力：`Number` に `Mode=0` `ModifyMode=1` `StartMode=1`。出席確認：`SignIn` に `Mode=0` `StartMode=1`）。`KeyValue` は、数字ならそのまま、英字なら A=1 と読む（旧ソフトと同じ。`VendorKeyValue.cs`）。複数選んだときに実機が送る形（「135」か別の形か）は未確認。機器チェック（`HardwareMonitor`）と同時に動かせるかも未確認。
- LAN 接続。通信部品の `BaseIP` に受信機の IP アドレスを入れてから、`Open(2, 受信機の番号)` を呼ぶ（旧ソフトと同じ順。その前に `ProtocolType=0`）。`BaseOnLine` の状態は 1=つながった、0=切れた、-1=つなぎ方の間違い、-2=受信機の間違い、-3=差し込み口の間違い。実機では未確認。旧ソフトに付いてくる設定の初期値は、受信機の番号 1、アドレス 200.200.100.251。利用者の本番機の値は未確認。利用者の受信機は1台で、PC と LAN ケーブルで直結。
- 通信部品の調べ書き（`VendorReport.cs`）は、Windows に入っている別の部品（scrrun.dll）の定義を読めることだけ自動ビルドで確かめた。メーカーの部品では未確認。
- 電波の強さの数字の目盛り、接続の種類の数字（USB を 1 としている）、キーパッドが送ってくる文字の形。

### 利用者の環境（利用者から聞いたこと。何度も聞き直さない）

- 今の本番機は Windows 7。旧ソフトはそこで動いている。keypoll（.NET 10）は Windows 7 では動かない（[Microsoft の対応表](https://learn.microsoft.com/dotnet/core/install/windows#supported-versions)で Windows 7 は対象外）。本番機で keypoll を動かす手順は頼まない。
- 受信機は1台。PC と LAN ケーブルで 1 対 1 につながっている。
- 機材は PowerCom の PC-2000 / PC-400 の系統、キーパッドは PC3 / PC4。
- 利用者は主に iPhone から連絡してくる。Mac は持っていない。
- 試すための Windows 10 / 11 の PC が手元にあるかは未確認。

### 利用者に試してもらうこと

- Windows 11 の PC で、README の「PowerPoint で投票を試す手順」。うまくいかないときは `%APPDATA%\keypoll\addin-error.txt` を送ってもらう。
- 本番機（Windows 7）から、旧ソフトの設定ファイル `BaseList.ini` と `System.ini` を写して送ってもらう（写すだけ。何も動かさない）。受信機の番号とアドレスが分かる。
- Windows 11 の PC で、受信機をつないで「設定」→「通信部品を取り込む」→「実機の受信機」（LAN ケーブルなら「LAN」と IP アドレス）→「全台をチェック」→ PowerPoint から投票。そのあと「記録ファイルの場所を開く」で出たファイルを送ってもらう。
- 本番で使っている PC では試さない。
