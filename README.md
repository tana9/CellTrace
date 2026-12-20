# CellTrace

Excelブックの**保存値・数式・参照関係**を確認する、読み取り専用のWindowsアプリです。数式がどのセルを読んでいるか、入力値がどこに使われるかを、Excel風の表でたどれます。Excel本体は不要で、元のブックは変更しません。

## 主な機能

- **セルの参照元と影響先**：どちらもツリーで何段でもたどれ、同一ブック内の別シートへ移動できます。名前付き範囲、一部のテーブル構造化参照にも対応します。
- **数式と保存値**：元の数式と、参照セルの数値を代入した表示を並べて確認できます。メモ・コメントも表示します。
- **要確認の一覧**：数式一覧の「要確認のみ」で、保存済みの数式エラー、保存結果の未取得、参照未確定を一覧化します。数式のずれの候補や、指定範囲とSUMの参照との差も調べられます。
- **HTML出力**：画面と同じ内容（全シート・メモ/コメント・外部ブックの値・数式のずれの候補）を、セル選択や参照ジャンプができるHTMLに保存できます。出力したHTMLはブラウザでオフライン閲覧できます。

## 使い方

1. Windowsで `CellTrace.exe` を起動します。起動には [Microsoft Edge WebView2 Runtime](https://developer.microsoft.com/microsoft-edge/webview2/) が必要です。
2. 「Excelを開く…」で `.xlsx` / `.xlsm` を選ぶか、ファイルを画面へドロップします。
3. セルを選び、右側で数式・参照元・影響先を確認します。同梱の `Sample.xlsx` を開くと、架空の売上ブックで試せます。まず `集計!B3` の参照元をクリックすると、売上明細へ移動します。

[操作ガイド](docs/USER_GUIDE.md)（アプリの「?」か F1 でも開けます）

## 対応範囲と共有時の注意

- 1つの `.xlsx` / `.xlsm` が対象です（`.xlsm` のマクロは実行しません）。Excelの再計算は行わず、ファイルに保存されている値を表示します。動的参照や外部ブックの参照先は確定できない場合があります。Excelの見た目を完全には再現しません。
- CellTraceは確認のためにブックを外部へアップロードしません。ただし、**出力したHTML自体にはブックの値や数式が含まれます**。非表示のシート・行・列、メモ・コメント、外部ブックのフォルダー名と保存値もすべて含まれます。共有前に内容を確認してください。

## ソースからビルド

Windows x64、.NET 11 SDK、Microsoft Edge WebView2 Runtime が必要です。

```powershell
dotnet run --project CellTrace/CellTrace.csproj
dotnet test --solution CellTrace.slnx
```

[Go Task](https://taskfile.dev/) を使う場合は、リポジトリ直下で `task release` を実行します。出力は `artifacts/release` の `CellTrace.exe` と `Sample.xlsx`（試用サンプル）です。実行ファイルは1本で、.NETランタイムとWeb画面を含みます。ツールバーの「サンプルを開く」は開発用で、Debugビルドにだけ表示します。WebView2 Runtimeは実行先に別途必要です。

Web画面のスクリプトは `CellTrace/Presentation/WebSource` のTypeScriptを編集します。`WebUi` のJavaScriptは生成物なので直接編集しません。編集後は `npm ci`、`npm run format`、`npm run build:web`、`npm run check:web` の順に実行します。整形はPrettierで、CIでは `npm run check:format` で確認します。C#は `.editorconfig` に従い、`dotnet format CellTrace.slnx` で整形します（CIでは `--verify-no-changes` で確認）。改行コードは `.gitattributes` でLFに統一しています。同梱サンプル `CellTrace/samples/SalesSample.xlsx` は `CellTrace.Tests/Infrastructure/SalesSample.cs` から生成します。生成コードを変えたら `task sample` で作り直してください（テストが、同梱ファイルと生成結果の内容の一致を確認します）。生成済みJavaScriptはリポジトリに含まれるため、通常のC#ビルドだけならNode.jsは不要です。

ブック、シート、セル、名前付き範囲、テーブル、数式解析・レビューの TypeScript 型は C# の `WorkbookSnapshot` から TypeGen で生成します。転送ヘッダー、HTMLレポート、数式レビュー応答、WebViewのメッセージIDもC#を基準にしています。変更時は `task web:types` で再生成し、`task web:types:check` で確認します。参照先の型を絞り込むロジックは手書きのままです。TypeGen は開発・CI 専用で、アプリのビルドや実行には不要です。

アプリのヘルプは `docs/USER_GUIDE.md` から `task help:build` で生成します。見出しから目次を生成し、オフライン検索とテーマを組み込みます。生成結果は `CellTrace/Presentation/Help/UserGuide.html` に保存され、アプリに同梱されます。ガイドや `tools/CellTrace.HelpGen` のテーマ・検索を変更したら再生成し、`task help:check` で最新であることを確認してください。

C#のテストはNUnitを使います。実際のWPF/WebView2でサンプルExcelの検索と数式一覧を操作するUIテストは、Windowsデスクトップで `task test:ui` を実行してください。WebView2 Runtimeが必要です。通常のテストとCIでは、デスクトップを必要としないテストだけを実行します。

GitHub Actions の **Checks** は、`main` へのpushとプルリクエストで、C#テスト・生成済みJavaScriptの整合性・Web画面のスモークテストを実行します。配布用EXEの公開は行いません。

[開発計画](docs/PLAN.md) · [公開前チェック](docs/PUBLISHING.md)

## ライセンス

CellTraceのコードは [MIT License](LICENSE) です。依存ライブラリにはそれぞれのライセンスが適用されます。[サードパーティ依存関係と通知](THIRD_PARTY_NOTICES.md) を参照してください。
