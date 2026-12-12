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
```

- 受信機アプリ（WPF）は Linux でもビルドだけはできる。動かして見た目を確かめるのは、GitHub の自動ビルド（Windows）が撮る画像で行う（`screenshots` という成果物）。
- 画面の撮影は `keypoll.exe --screenshot 画像.png --scenario alert --count 1000` の形。場面は `alert` `normal` `checking` `idle`。

## 作り

| 場所 | 中身 | 土台 |
| --- | --- | --- |
| `src/Keypoll.Core` | 判定、ケース集計、投票の集計、通信の窓口、名簿、練習用の機器 | .NET 10 |
| `src/Keypoll.Receiver` | 受信機アプリ（機器チェックの画面）。32ビット | .NET 10、WPF |
| `src/Keypoll.PowerPointAddIn` | パワポ用アドイン（作りかけ） | .NET Framework 4.8 |
| `tests/Keypoll.Core.Tests` | Core のテスト | xUnit |

- 受信機アプリが32ビットなのは、メーカーの通信部品が32ビット専用のため。
- アドインが .NET Framework なのは、PowerPoint に読み込まれる部品はそれでしか作れないため。Core（.NET 10）は参照できないので、通信は `LinkPipe.cs` に別に書いてある。
- 2つのソフトの間は、名前付きパイプ `keypoll-link` で、1行に JSON を1つ送り合う。頼みごとは `status` `start` `close` `tally` の4種類。

## 今の状態と次にやること（2026-12-12 時点）

### できていること

- 機器チェックの画面：バージョン 0.3.0 としてリリース済み。練習モード（架空のデータ）で動く。
- 受信機アプリの中で、アドインからの頼みごとを受ける窓口が動く。練習モードでは架空の投票が集計に入る（テスト済み）。
- アドインの部品のうち `LinkPipe.cs`（受信機アプリとの通信）と `CountBox.cs`（発表者画面の回答数の表示）。ビルドは通るが、動かしての確認はしていない。

### 次にやること：アドインの本体

`src/Keypoll.PowerPointAddIn/Connect.cs` をまだ書いていない。書く内容：

1. PowerPoint に読み込まれる COM アドインのクラス（`IDTExtensibility2` と `IRibbonExtensibility`）。PowerPoint の操作は `dynamic` で行い、Office の部品は参照しない。
2. リボンのタブ「keypoll」：受信機アプリの状態、質問の種類と選択肢の数、「このスライドを質問にする」「質問をやめる」「結果スライドを後ろに追加」「受付開始」「締切」。
3. 質問の設定はスライドのタグに入れる（`KEYPOLL_ID` `KEYPOLL_KIND` `KEYPOLL_CHOICES` `KEYPOLL_MAX`）。結果スライドには `KEYPOLL_RESULT_OF`。
4. スライドショーで質問スライドに入ったら受付を始め、出たら締め切る。結果スライドに入ったら締め切って、棒グラフを PowerPoint の図形で描く。
5. 受付中は 0.4 秒ごとに集計を取り、`CountBox` の数字を更新する。画面が1枚のときは `CountBox` を出さない。
6. 受信機アプリに「PowerPoint にアドインを入れる」「外す」のボタンを足す。利用者ごとのレジストリ（HKCU）に書くので、管理者の権限は要らない。64ビットと32ビットの両方の場所に書く。
7. 自動ビルドで、アドインの DLL を配布物の `addin` フォルダに入れる。`keypoll.slnx` にアドインのプロジェクトを足す。

確かめてある番号（Microsoft の部品の定義から読んだ物）：

- PowerPoint のイベントの窓口 `EApplication`：`914934C2-5A91-11CF-8700-00AA0060263B`
- スライドショー開始 2011、ページ送り 2013、スライドショー終了 2014
- `IRibbonExtensibility`：`000C0396-0000-0000-C000-000000000046`、`GetCustomUI` は 1 番
- `IDTExtensibility2`：`B65AD801-ABAF-11D0-BB8B-00A0C90F2744`（これは定義を読めておらず、記憶による。未確認）

### 未確認のこと

- 実機の受信機との通信すべて（`SunVoteDevice.cs`、`VendorLibrary.cs`）。こちらに Windows と受信機が無いため、一度も動かしていない。
- 実機での投票の受け取りは未実装（`SunVoteDevice.StartVoting` は「まだ作っていない」と返す）。通信部品の `Choices` などの機能を使う想定。
- 自動ビルドの環境には PowerPoint が無いので、アドインは動かして確かめられない。利用者の PC で試してもらう必要がある。
- 電波の強さの数字の目盛り、接続の種類の数字（USB を 1 としている）、キーパッドが送ってくる文字の形。

### 利用者に試してもらうこと

- Windows 11 の PC で、受信機を挿して「設定」→「旧ソフトのインストーラーから通信部品を取り込む」→「実機の受信機」→「全台をチェック」。そのあと「記録ファイルの場所を開く」で出たファイルを送ってもらう。
- 本番で使っている PC では試さない。
