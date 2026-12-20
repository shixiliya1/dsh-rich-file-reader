# DSH Rich File Reader

[中文](README.md) · [English](README.en.md) · [日本語](README.ja.md)

[![License: MITNC-1.0](https://img.shields.io/badge/License-MITNC--1.0-red.svg)](./LICENSE)

DSH Rich File Reader provides unified `read_rich_file` and `ocr_pdf` tools for DeepSeek Harness (DSH), plus an **Import document** button in the DSH Web composer.

## What it can read

- Images: `.png`, `.jpg`, `.jpeg`, `.webp`, and `.gif`. The plugin passes images to the current model through DSH's official attachment flow, so the selected model must support image input.
- Word: `.doc`, `.docx`, `.docm`, `.dotx`, and `.dotm`.
- Excel: `.xls`, `.xlsx`, `.xlsm`, `.xltx`, and `.xltm`.
- PowerPoint: `.ppt`, `.pptx`, `.pptm`, `.potx`, `.potm`, `.ppsx`, and `.ppsm`.
- PDF: `.pdf`. Text layers are extracted page by page. Scanned pages or pages without text are rendered locally and processed with OCR.
- OCR: `ocr_pdf` can force local OCR for every PDF page, which is useful for scans with incomplete text layers.

The DSH Web composer also gains an **Import document** button. It opens the browser's native file picker for Office and PDF files, extracts at most 24,000 characters in local memory, and appends only detected content to the current draft. Empty pages do not add placeholder text. Review the draft and send it normally for model analysis.

Importing does not save a copy of the file and does not depend on `host.pickDirectory`, so it avoids the 403 issue that can occur with that API in Edge.

Modern Office files are unpacked locally to extract text, cells, and formulas. Legacy binary Office files use the bundled prebuilt `office-oxide` parser. PDFs use local PDF.js processing; scanned pages use the bundled Tesseract.js runtime and English OCR data. No document content is uploaded to a third-party service, and no Python, Microsoft Office, or API key is required. Images continue to use DSH's attachment storage and model routing rather than an additional upload path from this plugin.

Web import uses offline English OCR data by default. For Chinese or other languages, call `ocr_pdf` with a Tesseract language key such as `chi_sim` or `eng+chi_sim`. When a language key that is not bundled is first used, Tesseract downloads its public recognition data but never uploads the document. Encrypted, corrupted, suspiciously large, or extension-spoofed legacy Office and PDF files return clear errors.

## Compatibility

- DSH `dsh-v0.1.3-alpha.1` built from the official source tag
- Node.js `^22.19.0 || >=24.0.0`

DSH is still a developer preview. After upgrading it, retest an image and representative Office files before relying on the plugin.

## Installation

`dsh-v0.1.3-alpha.1` is not published to npm. From an official source checkout of that tag after `pnpm install`, the release package is prebuilt:

```powershell
pnpm dsh plugin --profile web add https://github.com/shixiliya1/dsh-rich-file-reader/releases/download/v0.4.0/dsh-rich-file-reader-0.4.0.tgz
```

You can also install a pinned source version:

```powershell
pnpm dsh plugin --profile web add github:shixiliya1/dsh-rich-file-reader#v0.4.0
```

On the first installation, pnpm may block the native runtime dependencies used for legacy Office support. In the DSH profile identified by the failed command, allow only these exact package keys in `pnpm-workspace.yaml`, then rerun the same command:

```yaml
allowBuilds:
  koffi: true
  office-oxide: true
  tesseract.js: true
```

On common Windows, macOS, and Linux targets, these runtimes use prebuilt libraries supplied by their dependencies; they are not this plugin's `prepare` build. A source install also runs this package's `prepare` build. If pnpm reports additional exact package keys, follow its output.

Replace `web` with `headless` for a one-shot agent profile. To upgrade, run `plugin add` again with a newer release URL. To uninstall:

```powershell
pnpm dsh plugin --profile web remove dsh-rich-file-reader
```

Restart DSH after installation. The included `cordis.patch.yml` registers the tools automatically; no preset copy is needed.

## Usage

Ask DSH directly, for example:

```text
Read E:\docs\quarterly-report.ppt and summarize the conclusion of every slide.
```

Or call the tool explicitly:

```text
Call read_rich_file with file_path E:\docs\budget.xls and read the first 12000 characters.
```

For a scan:

```text
Call ocr_pdf with file_path E:\docs\scanned-contract.pdf and language chi_sim.
```

Use `offset` and `limit` to page through long documents. Each input file is limited to 20 MiB. The plugin extracts only relevant XML and limits total extracted XML to 32 MiB. PDF text is segmented by page, and pages with no recognized text do not produce placeholder sections.

### Importing through DSH Web

1. Restart DSH and open `http://127.0.0.1:3080`. **Import document** appears to the left of the composer.
2. Select `.doc/.docx`, `.xls/.xlsx`, `.ppt/.pptx`, or `.pdf`; other supported Office extensions are also accepted.
3. Wait for the import confirmation, review the text inserted into the draft, and send it when ready.

The draft receives only actual document text. The file name, type, and import state appear beside the button; XML-style wrappers, verbose import messages, and empty-page placeholders are not inserted. Scanned PDFs automatically use local English OCR. If no text can be recognized, the draft stays unchanged and the import error explains why.

Image requests reject text-only models and ask you to switch to an image-capable model. They never fall back to unreliable OCR text that could make a model believe it saw the image.

## Development and validation

```powershell
pnpm install --frozen-lockfile
pnpm run typecheck
pnpm test
pnpm pack
```

`test/office.test.mjs` creates in-memory DOCX, XLSX, PPTX, and text-PDF samples. It validates Word paragraphs and tables, Excel shared strings and formulas, PowerPoint slide ordering, PDF text extraction by page, and no-write Web importing. Before release, also validate OCR with a real scanned PDF. DSH image attachments and the browser button require end-to-end testing in a configured DSH Web profile.

## Publishing

```powershell
pnpm pack
git tag -a v0.4.0 -m "v0.4.0"
git push origin v0.4.0
gh release create v0.4.0 .\dsh-rich-file-reader-0.4.0.tgz --verify-tag --title "dsh-rich-file-reader v0.4.0" --generate-notes
```

## License

[MIT + NO CLAUDE License (MITNC-1.0)](./LICENSE)
