# keypoll の作業の決まり

無線キーパッドの投票ソフト PowerCom Elite（Windows 7 時代の物）を、Windows 11 で動くように作り直すリポ。

## 最初に読む物

- `docs/design.md`：詳細設計書
- `DESIGN.md`：画面の決まり（色、書体、状態の見せ方）
- `docs/STATUS.md`：今の状態、次にやること、未確認のこと。状態が変わったら、ここではなくそちらを直す

## 守ること

- 報告と画面と文書は、分かりやすい日本語で書く。「版」は使わず「バージョン」と書く。
- サンプルやテストのデータに実在の名前（人、会社、会場）を使わない。架空の名前にする。
- メーカーの通信部品（SunVote.dll など）は、リポにも配布物にも入れない。
- エラーを握りつぶさない。テストを通すためだけのごまかしをしない。
- 確認したことと、未確認のことを分けて報告する。
- コミットの作者メールは `info@seventh-well.com`。
- main への取り込みは、自動ビルドが通ってからなら確認なしで行ってよい。
- リリースは、`Directory.Build.props` のバージョンを上げて main に入れると自動で出る。
- テストは、変えた部分を1回、最後に全体を1回。通ったテストの再実行は頼まれたときだけ。
- 利用者の現場の情報（機材の番号、アドレス、設定ファイルの中身、旧ソフトの入手の経緯）は、このリポに書かない（公開リポのため）。
- 利用者は iPhone から連絡してくる。Mac は無い。
- 本番機は Windows 7 で、keypoll（.NET 10）は動かない（[Microsoft の対応表](https://learn.microsoft.com/dotnet/core/install/windows#supported-versions)）。本番機で動かす手順は頼まない。
- 締切は手で行う（スペースキー）。制限時間まわりの細かい食い違いは、急いで直さなくてよい。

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
- 2つのソフトの間は、名前付きパイプ `keypoll-link` で、1行に JSON を1つ送り合う。頼みごとは `status` `start` `close` `tally` `check` の5種類。`check` は機器チェックを始める（受付中は断る）。`status` の返事には機器チェックのまとめ（`check`）が付く。`start` の `join`（同じ質問が受付中ならやり直さない）と、`close` `tally` の `questionId`（質問の名指し）は、2台の PC から使うための物。
- ほかの PC のアドインからは TCP（標準のポート 47611）で同じ JSON を送る。つながると受信機アプリが1回きりの合図を送り、アドインは「JSON」と「合言葉で作った確かめの値（HMAC-SHA256）」を1行ずつ返す。1回の頼みごとごとにつなぎ直す。受信機アプリ側は `src/Keypoll.Core/LanLink.cs`、アドイン側は `LinkSettings.cs`（決まり）と `LinkPipe.cs`（通信）。食い違いは `LanLinkTests.cs` が見つける。
- アドインの「つなぐ先」と役目は `%APPDATA%\keypoll\addin-settings.txt` に保存する。バックアップ（見るだけ）は `start` も `close` も送らず、`status` と名指しの `tally` だけを使う。
- `keypoll.exe --lan-port 番号 --lan-key 合言葉` で、保存した設定を変えずに、その起動だけ LAN の窓口を開く（自動ビルドの中の確認用）。
- アドインは PowerPoint を `dynamic` で操作し、Office の部品は参照しない。使う機能の名前と番号は Microsoft の定義（NuGet の `Microsoft.Office.Interop.PowerPoint`、`MicrosoftOfficeCore`、`Microsoft.VisualStudio.Interop`）で確かめてある。新しい機能を使うときは、`FakePowerPoint.cs` にも同じ名前で足す。
- アドインのファイル：`Connect.cs`（本体）、`Ribbon.cs`（タブの定義）、`QuestionSpec.cs`（スライドのタグ）、`BarStyle.cs`（棒のデザイン、色、答えの名前の読み取り）、`BarLayout.cs`（結果の置き場所）、`CountBox.cs`（発表者画面の回答数）、`KeyHook.cs`（スペースキーの受け取り）、`LinkPipe.cs`（通信）。
- 旧ソフトの利用許諾は、書面の同意なしの逆コンパイルと解析を禁じている。新たに行う前に持ち主に確かめる。すでに分かった事実（設定の値、読み方）は使ってよいが、読んだ中身はリポに入れない。
- キーパッドが送る内容を集計が読める形にそろえる処理は `src/Keypoll.Core/VendorKeyValue.cs`。
- 通信部品の調べ書きは `src/Keypoll.Receiver/VendorReport.cs`（`keypoll.exe --vendor-report フォルダ 部品 書き出し先` でも動く）。つなぎ方の番号とアドレスの確かめは `src/Keypoll.Core/ReceiverConnection.cs`。
- アドインを入れる処理は `src/Keypoll.Receiver/AddInInstaller.cs`。DLL を `%APPDATA%\keypoll\addin` に写し、利用者ごとのレジストリ（HKCU）に書く。
