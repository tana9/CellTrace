# 公開前チェック

## ソースをpushする前

- [ ] 公開ライセンス（`LICENSE` のMIT）と著作権者の公開名を確認する。
- [ ] `git status --short`、`git diff --cached --name-only` とコミット履歴を確認する。実データ、出力レポート、トークン、私用メールアドレス、ローカルパスを含めない。
- [ ] サンプルのExcelを更新した場合は、セルだけでなく、文書プロパティ、コメントの作成者、外部リンク、非表示シートも確認する。業務データは使わない。
- [ ] `git remote -v` でpush先を確認し、リポジトリを公開にするか非公開にするか決める。公開URLやReleaseリンクは作成してからREADMEに追加する。

Gitの作者名・メールアドレスはファイルとは別に履歴から見えます。個人用メールではなく公開用の名前とGitHubのnoreplyアドレスを使います。コミット済みの内容はファイルを後から消すだけでは履歴から消えません。

## EXEを別途配布する前

- [ ] `dotnet test CellTrace.slnx` と `task release` を実行し、`artifacts/release` の `CellTrace.exe` と `Sample.xlsx` だけを新しいフォルダへコピーして起動する。`Sample.xlsx` を開き、HTML出力を試す。
- [ ] 解決済みのランタイム依存関係のバージョンを [第三者コンポーネント一覧](../THIRD_PARTY_NOTICES.md) と照合する。
- [ ] 上記一覧と、各パッケージ／ランタイムの**ライセンス・著作権表示・第三者通知の原文**を配布物に添付する。例えば `CellTrace.exe`、`Sample.xlsx`、`LICENSE`、`THIRD_PARTY_NOTICES.md`、`licenses/` をZIPにまとめる。実行に必要なファイルはEXE 1本のまま。
- [ ] 公開予定の配布物を最終確認する。開発用PDB、途中のビルド出力、`Sample.xlsx` 以外のExcelやHTMLは添付しない。
