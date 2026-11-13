import { docxToMarkdown, type DocxOptions } from './docx.ts';
import { pptxToMarkdown } from './pptx.ts';
import { xlsxToMarkdown } from './xlsx.ts';
import { pdfToMarkdown } from './pdf.ts';
import { visioToMarkdown } from './visio.ts';
import { embeddedMarkdown } from './embedded.ts';
import type { ImageText } from './image-text.ts';

export { docxToMarkdown, pptxToMarkdown, xlsxToMarkdown, pdfToMarkdown, visioToMarkdown, embeddedMarkdown };
export type { EmbeddedResult } from './embedded.ts';
export { flatten, type ImageText } from './image-text.ts';
export { ocrFiles, type OcrOptions } from './ocr.ts';
export type { DocxOptions } from './docx.ts';

export type DocumentExt = 'docx' | 'pptx' | 'xlsx' | 'pdf' | 'visio';

export interface ReadOptions extends DocxOptions {
	/** Recognised text for pictures inside docx / pptx files. */
	imageText?: ImageText;
	/** Append text from objects embedded in docx / pptx / xlsx files (default false). */
	embedded?: boolean;
	/** pptx: slides grouped under one heading up to this many characters (default 1800). */
	maxGroup?: number;
	/** xlsx: rows per table block (default 25). */
	rowsPerBlock?: number;
}

export interface ReadResult {
	markdown: string;
	images: number;
	tables: number;
	/** Embedded objects converted (only when opts.embedded). */
	embedded?: number;
	pages?: number;
	slides?: number;
	sheets?: number;
	diagrams?: number;
	skipped?: string[];
}

/** Converts one document to markdown. `ext` is the file type without the dot ("docx", "pptx", "xlsx", "pdf", "visio"; "vsdx" / "vdx" are accepted for visio). */
export async function readDocument(buf: Uint8Array, ext: string, opts: ReadOptions = {}): Promise<ReadResult> {
	const e = ext.replace(/^\./, '').toLowerCase();
	let r: ReadResult;
	if (e === 'docx') r = docxToMarkdown(buf, opts.imageText, { guideTemplateHeadings: opts.guideTemplateHeadings });
	else if (e === 'pptx') r = pptxToMarkdown(buf, opts.maxGroup, opts.imageText);
	else if (e === 'xlsx' || e === 'xlsm') r = xlsxToMarkdown(buf, opts.rowsPerBlock);
	else if (e === 'pdf') r = await pdfToMarkdown(buf);
	else if (e === 'visio' || e === 'vsdx' || e === 'vdx') r = visioToMarkdown(buf);
	else throw new Error(`doc-readers: unsupported file type "${ext}"`);
	if (opts.embedded && ['docx', 'pptx', 'xlsx', 'xlsm'].includes(e)) {
		const emb = embeddedMarkdown(buf);
		r = { ...r, markdown: r.markdown + emb.markdown, embedded: emb.extracted };
	}
	return r;
}
