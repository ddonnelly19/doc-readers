// Dependency-light .docx -> markdown: headings, lists, tables (pipe tables), bold/italic, hyperlinks.
// Images/diagrams are replaced by an "[image]" marker so gaps are visible and countable.
import { unzipSync, strFromU8 } from 'fflate';
import { flatten, type ImageText } from './image-text.ts';

const decode = (s: string) => s.replace(/&lt;/g, '<').replace(/&gt;/g, '>').replace(/&quot;/g, '"').replace(/&apos;/g, "'")
	.replace(/&#(\d+);/g, (_, n) => String.fromCodePoint(Number(n))).replace(/&#x([0-9a-f]+);/gi, (_, n) => String.fromCodePoint(parseInt(n, 16)))
	.replace(/&amp;/g, '&');

export interface DocxResult { markdown: string; images: number; tables: number; }

/** Top-level elements named `tag` in an XML fragment (nesting of the same tag, e.g. nested tables, is respected). */
function children(xml: string, tag: string) {
	const out: string[] = [];
	const open = new RegExp(`<${tag}[ >/]`, 'g');
	let m: RegExpExecArray | null;
	while ((m = open.exec(xml))) {
		let depth = 0, end = m.index;
		const re = new RegExp(`<(/?)${tag}[ >/]`, 'g');
		re.lastIndex = m.index;
		let t: RegExpExecArray | null;
		while ((t = re.exec(xml))) {
			const gt = xml.indexOf('>', t.index);
			if (!t[1] && xml[gt - 1] === '/') { // self-closing
				if (depth === 0) { end = gt + 1; break; }
				continue;
			}
			depth += t[1] ? -1 : 1;
			if (depth === 0) { end = gt + 1; break; }
		}
		out.push(xml.slice(m.index, end));
		open.lastIndex = end;
	}
	return out;
}

export interface DocxOptions {
	/** Also read the ServiceNow guide template's paragraph styles as headings (03Subhead / sectiontitle / Title2 = section, 04Subhead / Title3 = subsection). Off by default. */
	guideTemplateHeadings?: boolean;
}

export function docxToMarkdown(buf: Uint8Array, imageText?: ImageText, opts: DocxOptions = {}): DocxResult {
	const zip = unzipSync(buf, { filter: f => /^word\/(document\.xml|styles\.xml|_rels\/document\.xml\.rels)$/.test(f.name) });
	// mc:Fallback blocks are older-viewer copies of the mc:Choice shape beside them; reading both doubles the text.
	const doc = strFromU8(zip['word/document.xml']).replace(/<mc:Fallback\b[\s\S]*?<\/mc:Fallback>/g, '');
	const styles = zip['word/styles.xml'] ? strFromU8(zip['word/styles.xml']) : '';
	const rels = zip['word/_rels/document.xml.rels'] ? strFromU8(zip['word/_rels/document.xml.rels']) : '';
	const links = new Map<string, string>(), imageTargets = new Map<string, string>();
	for (const m of rels.matchAll(/<Relationship\b[^>]*>/g)) {
		const id = /Id="([^"]+)"/.exec(m[0])?.[1], target = /Target="([^"]+)"/.exec(m[0])?.[1];
		if (id && target && /hyperlink/.test(m[0])) links.set(id, decode(target));
		if (id && target && /\/image"/.test(m[0])) imageTargets.set(id, 'word/' + target.replace(/^\/?(word\/)?/, ''));
	}
	// styleId -> display name, to find "heading N" / "Title" whatever the style ids are
	const styleName = new Map<string, string>();
	for (const m of styles.matchAll(/<w:style\b[^>]*w:styleId="([^"]+)"[^>]*>[\s\S]*?<w:name w:val="([^"]+)"/g)) styleName.set(m[1], m[2]);

	let images = 0, tables = 0;

	function runText(p: string): string {
		let out = '';
		for (const part of p.split(/(<w:hyperlink\b[^>]*>[\s\S]*?<\/w:hyperlink>)/)) {
			const link = /^<w:hyperlink\b[^>]*r:id="([^"]+)"/.exec(part);
			let text = '';
			for (const r of children(part, 'w:r')) {
				if (/<w:drawing|<w:pict/.test(r)) {
					images++;
					// Text recognised in the picture (OCR), when available, keeps its place in the document.
					const seen = [...r.matchAll(/r:embed="([^"]+)"/g)].map(m => imageTargets.get(m[1])).filter((p): p is string => !!p)
						.map(p => imageText?.(p) ?? '').filter(Boolean);
					text += seen.length ? ` [image: ${flatten(seen.join(' | '))}] ` : ' [image] ';
				}
				let t = '';
				// </w:p> inside a run is a paragraph in a text box or shape: keep its text apart from the next paragraph's.
				for (const m of r.matchAll(/<w:t(?: [^>]*)?>([\s\S]*?)<\/w:t>|<w:tab\/>|<w:br\/>|<\/w:p>/g)) t += m[1] !== undefined ? decode(m[1]) : m[0] === '<w:br/>' ? '\n' : ' ';
				if (!t.trim()) { text += t; continue; }
				const bold = /<w:b\/>|<w:b w:val="(1|true)"\/>/.test(r), ital = /<w:i\/>|<w:i w:val="(1|true)"\/>/.test(r);
				const lead = /^\s*/.exec(t)![0], trail = /\s*$/.exec(t)![0], core = t.trim();
				text += lead + (bold && ital ? `***${core}***` : bold ? `**${core}**` : ital ? `*${core}*` : core) + trail;
			}
			out += link && links.has(link[1]) && text.trim() ? `[${text.trim()}](${links.get(link[1])})` : text;
		}
		return out.replace(/\*\*(\s*)\*\*/g, '$1').replace(/[ \t]+/g, ' ').trim();
	}

	function paragraph(p: string): string {
		const style = /<w:pStyle w:val="([^"]+)"/.exec(p)?.[1] ?? '';
		const name = styleName.get(style) ?? style;
		const text = runText(p);
		if (!text) return '';
		const key = `${style} ${name}`;
		if (/^toc/i.test(style) || /^toc/i.test(name)) return ''; // table of contents: page numbers only, no content
		// Level from standard Heading N / SNHeadingN styles, else (opt-in) the ServiceNow guide template (03 = section, 04 = subsection).
		const level = Number(/heading\s*(\d)/i.exec(key)?.[1] ?? 0)
			|| (!opts.guideTemplateHeadings ? 0 : /^03Subhead|^sectiontitle|^Title2/i.test(style) ? 2 : /^04Subhead|^Title3/i.test(style) ? 3 : 0);
		if (level) return `${'#'.repeat(Math.min(6, level))} ${text.replace(/\*\*/g, '')}`;
		if (/^Title1?$/i.test(style) || /^title$/i.test(name)) return `# ${text.replace(/\*\*/g, '')}`;
		if (/<w:numPr>/.test(p) || /bullet|list|^li$|number/i.test(key)) {
			const lvl = Number(/<w:ilvl w:val="(\d+)"/.exec(p)?.[1] ?? 0);
			return `${'  '.repeat(lvl)}- ${text}`;
		}
		return text;
	}

	function table(t: string): string {
		tables++;
		const rows = children(t, 'w:tr').map(tr => children(tr, 'w:tc').map(tc => {
			const cells = children(tc.replace(/<w:tbl>[\s\S]*<\/w:tbl>/, ''), 'w:p').map(runText).filter(Boolean);
			return cells.join('<br>').replace(/\|/g, '\\|');
		}));
		if (!rows.length) return '';
		const width = Math.max(...rows.map(r => r.length));
		const lines = rows.map(r => `| ${[...r, ...Array(width - r.length).fill('')].join(' | ')} |`);
		lines.splice(1, 0, `| ${Array(width).fill('---').join(' | ')} |`);
		return lines.join('\n');
	}

	const body = /<w:body>([\s\S]*)<\/w:body>/.exec(doc)?.[1] ?? '';
	const blocks: string[] = [];
	// Walk top-level body children in order: paragraphs and tables.
	const re = /<w:(p|tbl)[ >]/g;
	let m: RegExpExecArray | null;
	while ((m = re.exec(body))) {
		const tag = `w:${m[1]}`;
		const frag = children(body.slice(m.index), tag)[0];
		re.lastIndex = m.index + frag.length;
		const md = tag === 'w:p' ? paragraph(frag) : table(frag);
		if (md) blocks.push(md);
	}
	// List items tight together, everything else separated by blank lines.
	let markdown = '';
	blocks.forEach((b, i) => { markdown += i === 0 ? b : (/^\s*- /.test(b) && /^\s*- /.test(blocks[i - 1]) ? '\n' : '\n\n') + b; });
	return { markdown: markdown + '\n', images, tables };
}
