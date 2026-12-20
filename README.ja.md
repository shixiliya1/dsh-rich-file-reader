# DSH Rich File Reader

[中文](README.md) · [English](README.en.md) · [日本語](README.ja.md)

[![License: MITNC-1.0](https://img.shields.io/badge/License-MITNC--1.0-red.svg)](./LICENSE)

DSH Rich File Reader は、DeepSeek Harness（DSH）向けに統合された `read_rich_file` と `ocr_pdf` ツールを提供し、DSH Web の入力欄に **ドキュメントをインポート** ボタンを追加します。

## 読み取れる形式

- 画像: `.png`、`.jpg`、`.jpeg`、`.webp`、`.gif`。プラグインは DSH の公式添付フローで現在のモデルに画像を渡すため、選択したモデルは画像入力をサポートしている必要があります。
- Word: `.doc`、`.docx`、`.docm`、`.dotx`、`.dotm`。
- Excel: `.xls`、`.xlsx`、`.xlsm`、`.xltx`、`.xltm`。
- PowerPoint: `.ppt`、`.pptx`、`.pptm`、`.potx`、`.potm`、`.ppsx`、`.ppsm`。
- PDF: `.pdf`。テキストレイヤーをページ単位で抽出します。スキャンページまたはテキストのないページはローカルでレンダリングし、OCR を実行します。
- OCR: `ocr_pdf` は PDF の全ページにローカル OCR を強制実行できます。テキストレイヤーが不完全なスキャンに適しています。

DSH Web の入力欄には **ドキュメントをインポート** も表示されます。ブラウザー標準のファイル選択画面で Office または PDF を選ぶと、ローカルメモリ内で最大 24,000 文字を抽出し、実際に検出した内容だけを現在の下書きに追加します。空ページはプレースホルダーテキストを追加しません。下書きを確認してから通常どおり送信してください。

インポート時にファイルのコピーは保存されず、`host.pickDirectory` にも依存しません。そのため、Edge でこの API が 403 を返す問題を回避できます。

新しい Office ファイルはローカルで展開され、テキスト、セル、数式を抽出します。旧式のバイナリ Office ファイルは、同梱の事前ビルド済み `office-oxide` パーサーで読み取ります。PDF はローカルの PDF.js で処理し、スキャンページは同梱の Tesseract.js と英語 OCR データで処理します。ドキュメント内容を第三者サービスにアップロードすることはなく、Python、Microsoft Office、API キーも不要です。画像は DSH の添付ストレージとモデルルーティングを使い、このプラグインから追加でアップロードされません。

Web インポートでは既定でオフラインの英語 OCR データを使用します。中国語などでは、`ocr_pdf` に `chi_sim` や `eng+chi_sim` などの Tesseract 言語キーを指定してください。同梱されていない言語キーを初めて使う場合、Tesseract は公開の認識データをダウンロードしますが、ドキュメントをアップロードすることはありません。暗号化、破損、異常に大きい、または拡張子を偽装した旧式 Office/PDF ファイルは明確なエラーを返します。

## 互換性

- 公式 source tag からビルドした DSH `dsh-v0.1.3-alpha.1`
- Node.js `^22.19.0 || >=24.0.0`

DSH は開発者プレビュー段階です。更新後は、画像と代表的な Office ファイルで再テストしてください。

## インストール

`dsh-v0.1.3-alpha.1` は npm に公開されていません。公式 source tag の checkout で `pnpm install` を完了してから実行してください。Release パッケージは事前ビルド済みです。

```powershell
pnpm dsh plugin --profile web add https://github.com/shixiliya1/dsh-rich-file-reader/releases/download/v0.4.0/dsh-rich-file-reader-0.4.0.tgz
```

タグに固定したソース版もインストールできます。

```powershell
pnpm dsh plugin --profile web add github:shixiliya1/dsh-rich-file-reader#v0.4.0
```

初回インストール時、旧式 Office 対応で使うネイティブ実行時依存関係を pnpm がブロックすることがあります。失敗したコマンドが示す DSH profile の `pnpm-workspace.yaml` で、次の正確なパッケージキーだけを許可してから同じコマンドを再実行してください。

```yaml
allowBuilds:
  koffi: true
  office-oxide: true
  tesseract.js: true
```

一般的な Windows、macOS、Linux では、これらの実行時は依存関係が配布する事前ビルド済みライブラリを使用します。これはこのプラグインの `prepare` ビルドではありません。ソースインストールではこのパッケージの `prepare` も実行されます。pnpm が追加の正確なパッケージキーを示した場合は、その出力に従ってください。

一回限りの agent profile に入れる場合は `web` を `headless` に置き換えます。更新時は新しい Release URL で `plugin add` を再実行します。アンインストール:

```powershell
pnpm dsh plugin --profile web remove dsh-rich-file-reader
```

インストール後に DSH を再起動してください。付属の `cordis.patch.yml` がツールを自動登録するため、プリセットをコピーする必要はありません。

## 使い方

DSH に直接依頼できます。

```text
E:\docs\quarterly-report.ppt を読み、各スライドの結論を要約してください。
```

明示的にツールを呼ぶ場合:

```text
file_path を E:\docs\budget.xls、先頭 12000 文字として read_rich_file を呼び出してください。
```

スキャンの場合:

```text
file_path を E:\docs\scanned-contract.pdf、language を chi_sim として ocr_pdf を呼び出してください。
```

長いドキュメントには `offset` と `limit` を使用できます。入力ファイルは 20 MiB までです。プラグインは関連する XML だけを抽出し、抽出後 XML の合計を 32 MiB に制限します。PDF テキストはページごとに分割され、文字を認識できないページにプレースホルダーセクションは出力されません。

### DSH Web からのインポート

1. DSH を再起動し、`http://127.0.0.1:3080` を開きます。入力欄の左に **ドキュメントをインポート** が表示されます。
2. `.doc/.docx`、`.xls/.xlsx`、`.ppt/.pptx`、`.pdf` を選択します。その他の対応 Office 拡張子も選択できます。
3. インポート完了の表示を待ち、下書きに追加された内容を確認してから送信します。

下書きには実際の文書テキストだけが書き込まれます。ファイル名、種類、インポート状態はボタン横に表示され、XML 形式のラッパー、冗長なメッセージ、空ページのプレースホルダーは追加されません。スキャン PDF は自動的にローカルの英語 OCR を使います。文字をまったく認識できない場合は下書きを変更せず、失敗理由を表示します。

画像要求ではテキスト専用モデルを拒否し、画像対応モデルに切り替えるよう案内します。画像を見たとモデルに誤解させる不確実な OCR テキストへのフォールバックは行いません。

## 開発と検証

```powershell
pnpm install --frozen-lockfile
pnpm run typecheck
pnpm test
pnpm pack
```

`test/office.test.mjs` はメモリ内の最小 DOCX、XLSX、PPTX、テキスト PDF を作成し、Word の段落と表、Excel の共有文字列と数式、PowerPoint のスライド順、PDF のページ別テキスト抽出、ファイルを書き出さない Web インポートを検証します。リリース前には実際のスキャン PDF でも OCR を確認してください。DSH の画像添付フローとブラウザーボタンは、設定済みの DSH Web profile でエンドツーエンド検証が必要です。

## 公開

```powershell
pnpm pack
git tag -a v0.4.0 -m "v0.4.0"
git push origin v0.4.0
gh release create v0.4.0 .\dsh-rich-file-reader-0.4.0.tgz --verify-tag --title "dsh-rich-file-reader v0.4.0" --generate-notes
```

## ライセンス

[MIT + NO CLAUDE License (MITNC-1.0)](./LICENSE)
