# doc-readers

Local document readers shared by [sn-process-guides](../sn-process-guides) and, once switched over, [sn-skills](../sn-skills). Dependency-light: docx, pptx, xlsx, pdf and Visio to markdown, plus text recognition in pictures with the Windows built-in OCR engine. Nothing leaves the machine.

Extracted from sn-process-guides (`src/*-to-md.ts`, `embedded.ts`, `ocr-windows.ps1`) on 2026-11-13, with the per-file git history.

## Use

```ts
import { readDocument, ocrFiles } from 'doc-readers';

const r = await readDocument(fs.readFileSync('guide.docx'), 'docx', { embedded: true });
// r = { markdown, images, tables, embedded?, pages? | slides? | sheets? | diagrams?, skipped? }

const text = await ocrFiles(['a.png', 'b.png'], { workers: 3, batch: 15 }); // { 'a.png': '…', … } (Windows only)
```

- `readDocument(buf, ext, opts)`: `ext` is `docx`, `pptx`, `xlsx`, `pdf` or `visio` (`vsdx` / `vdx` accepted). Async because PDF is.
  Options: `imageText` (a function `mediaPath => text` for pictures inside docx / pptx; the caller owns the OCR results), `embedded` (append text from embedded workbooks, documents and OLE packages; default off), `maxGroup` (pptx), `rowsPerBlock` (xlsx), `guideTemplateHeadings` (docx; see below).
- The per-format functions are exported too: `docxToMarkdown`, `pptxToMarkdown`, `xlsxToMarkdown`, `pdfToMarkdown`, `visioToMarkdown`, `embeddedMarkdown`.
- `ocrFiles(paths, { workers = 3, batch = 15, onResult })`: one powershell process per batch, `workers` at a time; `onResult` fires per file so a caller can stream results to disk. Throws a clear error when not on Windows. Needs an OCR language pack (English by default).
- `guideTemplateHeadings` (docx, default off): also read the ServiceNow guide template's paragraph styles as headings (`03Subhead`, `sectiontitle`, `Title2` = section; `04Subhead`, `Title3` = subsection). Standard Word `Heading N` and `Title` styles are always read.

## Build and test

`dist/` is built JavaScript with `.d.ts` files, so consumers need neither a TypeScript loader nor Node's type stripping (Node refuses to strip types under `node_modules`).

```
npm install          # also builds dist/ (the prepare script)
npm run build        # tsc, then copies ocr-windows.ps1 beside dist/ocr.js (tsx scripts/copy-assets.mjs)
npm test             # node --test over tests/*.test.ts, straight from src/ (Node >= 22.18)
```

Consume it with a `file:../doc-readers` dependency (or a git URL; `prepare` builds on install). Libraries it uses: `fflate`, `pdfjs-dist`.

## Boundaries

This library imports nothing from any document corpus. Picture-to-text lookup, OCR result storage, the image index and search live with the caller.
