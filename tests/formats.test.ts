import test from 'node:test';
import assert from 'node:assert/strict';
import { zipSync, strToU8 } from 'fflate';
import { docxToMarkdown } from '../src/docx-to-md.ts';
import { pptxToMarkdown } from '../src/pptx-to-md.ts';
import { xlsxToMarkdown } from '../src/xlsx-to-md.ts';
import { visioToMarkdown } from '../src/visio-to-md.ts';
import { embeddedMarkdown } from '../src/embedded.ts';
import { chunkMarkdown } from '../src/index-build.ts';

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

test('chunking: an oversized table is kept whole rather than cut mid-row', () => {
	const table = Array.from({ length: 80 }, (_, i) => `| row ${i} | ${'x'.repeat(40)} |`).join('\n');
	const c = chunkMarkdown(`## T\n\n${table}`, 'Doc', 500);
	assert.equal(c.length, 1);
});

test('image text: svg text, word-likeness filter and one-line flattening', async () => {
	const { svgText } = await import('../src/ocr.ts');
	const { looksLikeText, flatten } = await import('../src/image-text.ts');
	assert.equal(svgText('<svg><text x="1">Create <tspan>work</tspan> order</text><text>Close</text></svg>'), 'Create  work  order\nClose'.replace(/ {2}/g, ' '));
	const { tokenize } = await import('../src/bm25.ts');
	const vocab = new Set(tokenize('create work order close')); // the index holds stemmed terms
	assert.equal(looksLikeText('Create work order close', vocab), true);
	assert.equal(looksLikeText('iddiaiaiaiaiaiaia iiii iiii', vocab), false);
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
