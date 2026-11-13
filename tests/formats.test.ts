import test from 'node:test';
import assert from 'node:assert/strict';
import { zipSync, strToU8 } from 'fflate';
import { docxToMarkdown } from '../src/docx.ts';
import { pptxToMarkdown } from '../src/pptx.ts';
import { xlsxToMarkdown } from '../src/xlsx.ts';
import { visioToMarkdown } from '../src/visio.ts';
import { embeddedMarkdown } from '../src/embedded.ts';
import { readDocument } from '../src/index.ts';

const A = 'xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main" xmlns:p="http://schemas.openxmlformats.org/presentationml/2006/main" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships"';

const pptx = zipSync({
	'ppt/presentation.xml': strToU8(`<p:presentation ${A}><p:sldIdLst><p:sldId id="1" r:id="rId2"/><p:sldId id="2" r:id="rId1"/></p:sldIdLst></p:presentation>`),
	'ppt/_rels/presentation.xml.rels': strToU8('<Relationships><Relationship Id="rId1" Target="slides/slide1.xml"/><Relationship Id="rId2" Target="slides/slide2.xml"/></Relationships>'),
	// slide2 is listed first in the presentation order even though its file number is higher
	'ppt/slides/slide2.xml': strToU8(`<p:sld ${A}><p:sp><p:nvSpPr><p:nvPr><p:ph type="title"/></p:nvPr></p:nvSpPr><p:txBody><a:p><a:r><a:t>Agenda</a:t></a:r></a:p></p:txBody></p:sp>
<mc:AlternateContent><mc:Choice><p:sp><p:txBody><a:p><a:r><a:t>Welcome</a:t></a:r></a:p></p:txBody></p:sp></mc:Choice><mc:Fallback><p:sp><p:txBody><a:p><a:r><a:t>Welcome</a:t></a:r></a:p></p:txBody></p:sp></mc:Fallback></mc:AlternateContent>
<p:sp><p:txBody><a:p><a:r><a:t>Build</a:t></a:r></a:p></p:txBody></p:sp><p:sp><p:txBody><a:p><a:r><a:t>Build</a:t></a:r></a:p></p:txBody></p:sp></p:sld>`),
	'ppt/slides/slide1.xml': strToU8(`<p:sld ${A}><p:sp><p:txBody><a:p><a:r><a:t>Second slide text</a:t></a:r></a:p></p:txBody></p:sp><p:pic></p:pic></p:sld>`),
	'ppt/slides/_rels/slide1.xml.rels': strToU8('<Relationships><Relationship Target="../notesSlides/notesSlide1.xml"/></Relationships>'),
	'ppt/notesSlides/notesSlide1.xml': strToU8(`<p:notes ${A}><p:sp><p:txBody><a:p><a:r><a:t>Say hello</a:t></a:r></a:p></p:txBody></p:sp></p:notes>`)
});

test('pptx: presentation order, title, fallback copy dropped, real repeats kept, notes, pictures', () => {
	const r = pptxToMarkdown(pptx);
	assert.ok(r.markdown.indexOf('Agenda') < r.markdown.indexOf('Second slide text'));
	assert.equal(r.markdown.match(/Welcome/g)?.length, 1); // the mc:Fallback copy is not read
	assert.equal(r.markdown.match(/Build/g)?.length, 2); // the same text in two shapes (a status under two stages) is kept
	assert.match(r.markdown, /\*Notes:\* Say hello/);
	assert.equal(r.images, 1);
	assert.equal(r.slides, 2);
});

const S = 'xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships"';
const xlsx = zipSync({
	'xl/workbook.xml': strToU8(`<workbook ${S}><sheets><sheet name="Stories" sheetId="1" r:id="rId1"/></sheets></workbook>`),
	'xl/_rels/workbook.xml.rels': strToU8('<Relationships><Relationship Id="rId1" Target="worksheets/sheet1.xml"/></Relationships>'),
	'xl/sharedStrings.xml': strToU8(`<sst ${S}><si><t>Name</t></si><si><t>Pipe | here</t></si></sst>`),
	'xl/worksheets/sheet1.xml': strToU8(`<worksheet ${S}><sheetData>
<row r="1"><c r="A1" t="s"><v>0</v></c><c r="C1" t="inlineStr"><is><t>Count</t></is></c></row>
<row r="2"><c r="A2" t="s"><v>1</v></c><c r="C2"><v>42</v></c></row></sheetData></worksheet>`)
});

test('xlsx: sheet table, sparse columns, shared and inline strings, escaped pipes', () => {
	const r = xlsxToMarkdown(xlsx);
	assert.match(r.markdown, /## Sheet: Stories/);
	assert.match(r.markdown, /\| Name \|  \| Count \|/);
	assert.match(r.markdown, /\| Pipe \\\| here \|  \| 42 \|/);
});

test('visio: vdx pages inside a zip, macOS metadata ignored', () => {
	const zip = zipSync({
		'Flows/Vdx/Flow.vdx': strToU8('<VisioDocument><Pages><Page ID="0" Name="Dispatch"><Shapes><Shape><Text>Create <cp/>work order</Text></Shape><Shape><Text>Dispatch</Text></Shape></Shapes></Page></Pages></VisioDocument>'),
		'__MACOSX/Flows/Vdx/._Flow.vdx': strToU8('<Page Name="junk"><Text>junk</Text></Page>')
	});
	const r = visioToMarkdown(zip);
	assert.match(r.markdown, /## Flow - Dispatch/);
	assert.match(r.markdown, /- Create work order/);
	assert.doesNotMatch(r.markdown, /junk/);
	assert.equal(r.diagrams, 1);
});

test('embedded: workbook inside a pptx is appended once and nested under its own heading', () => {
	const host = zipSync({ 'ppt/embeddings/Microsoft_Excel_Worksheet.xlsx': xlsx, 'ppt/embeddings/Microsoft_Excel_Worksheet1.xlsx': xlsx, 'ppt/embeddings/oleObject1.bin': new Uint8Array([1, 2, 3]) });
	const r = embeddedMarkdown(host);
	assert.equal(r.extracted, 1);
	assert.equal(r.skipped, 1); // the unreadable .bin; the repeated workbook is not counted
	assert.match(r.markdown, /## Embedded object: Microsoft_Excel_Worksheet\.xlsx/);
	assert.match(r.markdown, /#### Sheet: Stories/);
});

test('image text: flatten joins lines into one', async () => {
	const { flatten } = await import('../src/image-text.ts');
	assert.equal(flatten('a\n\n b \nc'), 'a | b | c');
});

test('docx: picture text appears in place of the image marker when a lookup is supplied', () => {
	const W = 'xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main" xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships"';
	const d = zipSync({
		'word/_rels/document.xml.rels': strToU8('<Relationships><Relationship Id="rId5" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/image" Target="media/image1.png"/></Relationships>'),
		'word/document.xml': strToU8(`<w:document ${W}><w:body><w:p><w:r><w:drawing><a:blip r:embed="rId5"/></w:drawing></w:r></w:p></w:body></w:document>`)
	});
	assert.match(docxToMarkdown(d, p => p === 'word/media/image1.png' ? 'Save | Cancel' : '').markdown, /\[image: Save \| Cancel\]/);
	assert.match(docxToMarkdown(d).markdown, /\[image\]/);
});

// Minimal PDF with a text object per entry: [size, x, y, text] on each page.
// links: [x1, y1, x2, y2, url] link annotations on every page.
function makePdf(pages: [number, number, number, string][][], links: [number, number, number, number, string][] = []): Uint8Array {
	const objs: string[] = [];
	const add = (s: string) => objs.push(s) && objs.length;
	add('<< /Type /Catalog /Pages 2 0 R >>');
	add(`<< /Type /Pages /Kids [${pages.map((_, i) => `${4 + i * 2} 0 R`).join(' ')}] /Count ${pages.length} >>`);
	add('<< /Type /Font /Subtype /Type1 /BaseFont /Helvetica >>');
	pages.forEach((items, i) => {
		const stream = items.map(([size, x, y, t]) => `BT /F1 ${size} Tf ${x} ${y} Td (${t}) Tj ET`).join('\n');
		add(`<< /Type /Page /Parent 2 0 R /MediaBox [0 0 612 792] /Resources << /Font << /F1 3 0 R >> >> /Contents ${5 + i * 2} 0 R${links.length ? ` /Annots [${links.map((_, k) => `${4 + pages.length * 2 + k} 0 R`).join(' ')}]` : ''} >>`);
		add(`<< /Length ${stream.length} >>\nstream\n${stream}\nendstream`);
	});
	for (const [x1, y1, x2, y2, url] of links) add(`<< /Type /Annot /Subtype /Link /Rect [${x1} ${y1} ${x2} ${y2}] /Border [0 0 0] /A << /S /URI /URI (${url}) >> >>`);
	let out = '%PDF-1.4\n';
	const offsets = objs.map((o, i) => { const at = out.length; out += `${i + 1} 0 obj\n${o}\nendobj\n`; return at; });
	const xref = out.length;
	out += `xref\n0 ${objs.length + 1}\n0000000000 65535 f \n${offsets.map(o => `${String(o).padStart(10, '0')} 00000 n \n`).join('')}trailer\n<< /Size ${objs.length + 1} /Root 1 0 R >>\nstartxref\n${xref}\n%%EOF\n`;
	return new TextEncoder().encode(out);
}

test('pdf: a footer repeated on every page does not become the body size', async () => {
	const { pdfToMarkdown } = await import('../src/pdf.ts');
	// Different wording per page (page numbers alone would be normalised away and the lines dropped as running headers).
	const words = ['alpha', 'bravo', 'charlie', 'delta', 'echo', 'foxtrot'];
	const page = (n: number): [number, number, number, string][] => [
		...(n === 0 ? [[20, 50, 740, 'Guide Title'] as [number, number, number, string]] : []),
		[10, 50, 700, `The ${words[n]} step configures the process for each request.`],
		[10, 50, 680, `Approvers review the ${words[(n + 1) % 6]} change before release.`],
		// Longer in total than the body text, as in the real guide that broke (18,360 footer characters against 16,533 of body).
		[6, 50, 30, 'Copyright footer repeated on every single page of this guide document with a long legal notice about confidentiality, licensing, redistribution and permitted use of the material contained within'],
	];
	const r = await pdfToMarkdown(makePdf([0, 1, 2, 3, 4, 5].map(page)));
	assert.match(r.markdown, /^# Guide Title$/m);
	assert.doesNotMatch(r.markdown, /^#+ The \w+ step/m); // body lines are paragraphs, not headings
	assert.match(r.markdown, /^The bravo step configures/m);
});

test('pdf: link targets are listed with the text under them; two labels may share a URL', async () => {
	const { pdfToMarkdown } = await import('../src/pdf.ts');
	const page: [number, number, number, string][] = [[12, 50, 700, 'Product Documentation'], [12, 50, 650, 'Release Notes'], [12, 50, 600, 'Community'], [12, 200, 600, 'Hub']];
	const r = await pdfToMarkdown(makePdf([page], [
		[45, 695, 200, 715, 'https://example.com/docs'], [45, 645, 200, 665, 'https://example.com/rn'],
		[45, 595, 120, 615, 'https://example.com/shared'], [195, 595, 260, 615, 'https://example.com/shared'],
	]));
	const lines = r.markdown.split('\n');
	for (const l of ['- Product Documentation: https://example.com/docs', '- Release Notes: https://example.com/rn', '- Community: https://example.com/shared', '- Hub: https://example.com/shared']) assert.ok(lines.includes(l), l + r.markdown);
});

test('readDocument: dispatches by extension, embedded is opt-in, unknown types throw', async () => {
	const d = await readDocument(pptx, '.PPTX');
	assert.equal(d.slides, 2);
	assert.equal(d.embedded, undefined);
	const host = zipSync({ 'ppt/slides/slide1.xml': strToU8(`<p:sld ${A}/>`), 'ppt/embeddings/Book.xlsx': xlsx });
	const e = await readDocument(host, 'pptx', { embedded: true });
	assert.equal(e.embedded, 1);
	assert.match(e.markdown, /Embedded object: Book.xlsx/);
	assert.match((await readDocument(xlsx, 'xlsx')).markdown, /## Sheet: Stories/);
	await assert.rejects(readDocument(xlsx, 'txt'), /unsupported file type/);
});

test('ocrFiles: fails with a clear message off Windows', { skip: process.platform === 'win32' }, async () => {
	const { ocrFiles } = await import('../src/ocr.ts');
	await assert.rejects(ocrFiles(['x.png']), /needs Windows/);
});
