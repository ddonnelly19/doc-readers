// tsc emits only .js and .d.ts; the OCR script is a plain asset that has to sit beside dist/ocr.js.
import fs from 'node:fs';
fs.copyFileSync(new URL('../src/ocr-windows.ps1', import.meta.url), new URL('../dist/ocr-windows.ps1', import.meta.url));
