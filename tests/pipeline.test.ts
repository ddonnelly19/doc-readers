import test from 'node:test';
import assert from 'node:assert/strict';
import { zipSync, strToU8 } from 'fflate';
import { docxToMarkdown } from '../src/docx-to-md.ts';
import { chunkMarkdown } from '../src/index-build.ts';
import { tokenize } from '../src/bm25.ts';
import { parseCsv } from '../src/common.ts';

const W = 'xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main"';
const docx = zipSync({
	'word/styles.xml': strToU8(`<w:styles ${W}><w:style w:type="paragraph" w:styleId="H1"><w:name w:val="heading 1"/></w:style></w:styles>`),
	'word/document.xml': strToU8(`<w:document ${W}><w:body>
<w:p><w:pPr><w:pStyle w:val="H1"/></w:pPr><w:r><w:t>Roles</w:t></w:r></w:p>
<w:p><w:r><w:rPr><w:b/></w:rPr><w:t>Owner</w:t></w:r><w:r><w:t xml:space="preserve"> approves &amp; signs.</w:t></w:r></w:p>
<w:tbl><w:tr><w:tc><w:p><w:r><w:t>Role</w:t></w:r></w:p></w:tc><w:tc><w:p><w:r><w:t>Duty</w:t></w:r></w:p></w:tc></w:tr>
<w:tr><w:tc><w:p><w:r><w:t>Manager</w:t></w:r></w:p></w:tc><w:tc><w:p><w:r><w:drawing/></w:r></w:p></w:tc></w:tr></w:tbl>
</w:body></w:document>`)
});

test('docx: headings, bold, entities, tables, images', () => {
	const r = docxToMarkdown(docx);
	assert.match(r.markdown, /^# Roles/);
	assert.match(r.markdown, /\*\*Owner\*\* approves & signs\./);
	assert.match(r.markdown, /\| Role \| Duty \|\n\| --- \| --- \|\n\| Manager \| \[image\] \|/);
	assert.equal(r.tables, 1);
	assert.equal(r.images, 1);
});

test('chunking keeps heading trail', () => {
	const c = chunkMarkdown('# A\n\nintro\n\n## B\n\nbody text', 'Doc');
	assert.deepEqual(c.map(x => x.section), ['A', 'A > B']);
});

test('tokenizer strips plurals and stopwords', () => {
	assert.deepEqual(tokenize('The approvals of changes'), ['approval', 'chang']);
});

test('csv quotes', () => {
	assert.deepEqual(parseCsv('a,b\n"x, ""y""",2\n'), [{ a: 'x, "y"', b: '2' }]);
});

test('docx: mc:Fallback copy of a shape is not read, and shape paragraphs stay apart', () => {
	const MC = 'xmlns:mc="http://schemas.openxmlformats.org/markup-compatibility/2006"';
	const shape = (a: string, b: string) => `<w:txbxContent><w:p><w:r><w:t>${a}</w:t></w:r></w:p><w:p><w:r><w:t>${b}</w:t></w:r></w:p></w:txbxContent>`;
	const d = zipSync({
		'word/document.xml': strToU8(`<w:document ${W} ${MC}><w:body><w:p><w:r><mc:AlternateContent><mc:Choice>${shape('Change Models', 'Use Flows')}</mc:Choice><mc:Fallback>${shape('Change Models', 'Use Flows')}</mc:Fallback></mc:AlternateContent></w:r></w:p></w:body></w:document>`)
	});
	const r = docxToMarkdown(d);
	assert.equal(r.markdown.match(/Change Models/g)?.length, 1);
	assert.doesNotMatch(r.markdown, /ModelsUse/);
});

test('docx: <w:tab/> before text does not swallow markup', () => {
	const d = zipSync({
		'word/document.xml': strToU8(`<w:document ${W}><w:body><w:p><w:r><w:tab/><w:t>after tab</w:t></w:r><w:r><w:t>next</w:t></w:r></w:p></w:body></w:document>`)
	});
	const r = docxToMarkdown(d);
	assert.doesNotMatch(r.markdown, /<w:/);
	assert.match(r.markdown, /after tab/);
});
