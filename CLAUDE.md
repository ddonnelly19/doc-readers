# CLAUDE.md — doc-readers

Shared document readers (docx, pptx, xlsx, pdf, Visio to markdown; Windows OCR). See [README.md](README.md) for the API.

- Source is TypeScript in `src/`, run in tests by Node's own type stripping (`npm test`) and built to `dist/` with `tsc` (`npm run build`). Use `tsx` for scripts; never `node`, `npx tsx` or `ts-node` directly.
- Imports inside `src/` use `.ts` extensions; the build rewrites them to `.js`.
- Dependencies: `fflate` and `pdfjs-dist` only. Consumers (sn-process-guides, sn-skills) must not need them directly.
- Keep this library free of corpus code: no imports from sn-process-guides (`common.ts`, `bm25.ts`, the image index). Picture text comes in as the `imageText` function.
- No client or instance names or personal data in code, tests or fixtures; use prod / QA / dev if an example needs them.
- Users: sn-process-guides (`src/extract.ts`, `src/ocr.ts`); sn-skills `scripts/kb-attachments.mjs` and `kb-images.mjs` will move to it after the attachment pass finishes.
