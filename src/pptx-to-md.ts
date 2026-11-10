// .pptx -> markdown: slide text in presentation order, titles, tables, and speaker notes.
// Consecutive slides are grouped into sections of roughly maxGroup characters so chunks carry enough context.
// Pictures, charts and SmartArt text in graphic frames are not read: pictures are counted as images.
import { unzipSync, strFromU8 } from 'fflate';
import { flatten, type ImageText } from './image-text.ts';

const decode = (s: string) => s.replace(/&lt;/g, '<').replace(/&gt;/g, '>').replace(/&quot;/g, '"').replace(/&apos;/g, "'")
	.replace(/&#(\d+);/g, (_, n) => String.fromCodePoint(Number(n))).replace(/&amp;/g, '&');

function paragraphs(xml: string): string[] {
	const out: string[] = [];
	for (const p of xml.match(/<a:p>[\s\S]*?<\/a:p>|<a:p [\s\S]*?<\/a:p>/g) ?? []) {
		const text = [...p.matchAll(/<a:t>([\s\S]*?)<\/a:t>|<a:t [^>]*>([\s\S]*?)<\/a:t>|<a:br\/>/g)].map(m => m[0] === '<a:br/>' ? ' ' : decode(m[1] ?? m[2] ?? '')).join('').replace(/\s+/g, ' ').trim();
		if (text) out.push(text);
	}
	return out;
}

function slideToMd(slideXml: string): { title: string; body: string; images: number; tables: number } {
	// mc:Fallback blocks are older-viewer copies of the mc:Choice content next to them; reading both doubles the text.
	const xml = slideXml.replace(/<mc:Fallback\b[\s\S]*?<\/mc:Fallback>/g, '');
	let title = '', images = (xml.match(/<p:pic>/g) ?? []).length, tables = 0;
	const parts: string[] = [], shapes: string[] = [];
	// Tables first so their cell text is not repeated as loose paragraphs.
	const noTables = xml.replace(/<a:tbl>[\s\S]*?<\/a:tbl>/g, tbl => {
		tables++;
		const rows = (tbl.match(/<a:tr[ >][\s\S]*?<\/a:tr>/g) ?? []).map(tr => (tr.match(/<a:tc[ >][\s\S]*?<\/a:tc>/g) ?? []).map(tc => paragraphs(tc).join('<br>').replace(/\|/g, '\\|')));
		if (rows.length) {
			const w = Math.max(...rows.map(r => r.length));
			const lines = rows.map(r => `| ${[...r, ...Array(w - r.length).fill('')].join(' | ')} |`);
			lines.splice(1, 0, `| ${Array(w).fill('---').join(' | ')} |`);
			parts.push(lines.join('\n'));
		}
		return '';
	});
	for (const sp of noTables.match(/<p:sp>[\s\S]*?<\/p:sp>/g) ?? []) {
		const ph = /<p:ph\b[^>]*type="(\w+)"/.exec(sp)?.[1];
		if (ph === 'sldNum' || ph === 'dt' || ph === 'ftr') continue;
		// Alternate-content fallbacks (stripped above) repeat a shape's text. Repeats between shapes are real
		// (the same status under two stages), so only exact repeats inside one shape's list are kept as they are.
		const paras = paragraphs(sp);
		if (!paras.length) continue;
		if (ph === 'title' || ph === 'ctrTitle') title ||= paras.join(' ');
		else parts.unshift(paras.map(t => `- ${t}`).join('\n'));
	}
	// unshift reversed shape order; restore reading order of the text shapes (tables stay last)
	return { title, body: parts.join('\n\n'), images, tables };
}

export function pptxToMarkdown(buf: Uint8Array, maxGroup = 1800, imageText?: ImageText): { markdown: string; images: number; tables: number; slides: number } {
	const z = unzipSync(buf, { filter: f => /^ppt\/(presentation\.xml|_rels\/presentation\.xml\.rels|slides\/(_rels\/)?slide\d+\.xml(\.rels)?|notesSlides\/notesSlide\d+\.xml)$/.test(f.name) });
	const pres = strFromU8(z['ppt/presentation.xml']), rels = strFromU8(z['ppt/_rels/presentation.xml.rels']);
	const target = new Map([...rels.matchAll(/<Relationship\b[^>]*>/g)].map(m => [/Id="([^"]+)"/.exec(m[0])?.[1], /Target="([^"]+)"/.exec(m[0])?.[1]]));
	const order = [...pres.matchAll(/<p:sldId\b[^>]*r:id="([^"]+)"/g)].map(m => target.get(m[1])).filter((t): t is string => !!t).map(t => 'ppt/' + t.replace(/^\/?(ppt\/)?/, ''));

	let images = 0, tables = 0;
	const slides: { n: number; title: string; text: string }[] = [];
	order.forEach((path, i) => {
		const xml = z[path] && strFromU8(z[path]);
		if (!xml) return;
		const s = slideToMd(xml);
		images += s.images; tables += s.tables;
		const relsFile = z[path.replace('slides/', 'slides/_rels/') + '.rels'];
		const notePath = relsFile && /notesSlides\/(notesSlide\d+\.xml)/.exec(strFromU8(relsFile))?.[1];
		const notes = notePath && z[`ppt/notesSlides/${notePath}`]
			? paragraphs(strFromU8(z[`ppt/notesSlides/${notePath}`])).filter(t => !/^\d+$/.test(t)).join(' ') : '';
		// Text recognised in the slide's pictures (OCR), when available.
		const rels = relsFile ? strFromU8(relsFile) : '';
		const idTarget = new Map([...rels.matchAll(/<Relationship\b[^>]*>/g)].map(m => [/Id="([^"]+)"/.exec(m[0])?.[1], /Target="([^"]+)"/.exec(m[0])?.[1]]));
		const picTexts = [...xml.matchAll(/r:embed="([^"]+)"/g)].map(m => idTarget.get(m[1])).filter((t): t is string => !!t && /media\//.test(t))
			.map(t => imageText?.('ppt/' + t.replace(/^\.\.\//, '').replace(/^\/?(ppt\/)?/, '')) ?? '').filter(Boolean);
		const imageLine = picTexts.length ? `*Image text:* ${flatten(picTexts.join(' | '), 600)}` : '';
		const text = [s.body, imageLine, notes && `*Notes:* ${notes}`].filter(Boolean).join('\n\n');
		if (s.title || text) slides.push({ n: i + 1, title: s.title, text });
	});

	const out: string[] = [];
	let group: string[] = [], size = 0, first = 0, last = 0, groupTitle = '';
	const flush = () => {
		if (!group.length) return;
		out.push(`## Slides ${first}${last > first ? `-${last}` : ''}${groupTitle ? `: ${groupTitle}` : ''}\n\n${group.join('\n\n')}`);
		group = []; size = 0; groupTitle = '';
	};
	for (const s of slides) {
		const block = `**Slide ${s.n}${s.title ? `: ${s.title}` : ''}**${s.text ? `\n\n${s.text}` : ''}`;
		if (size && size + block.length > maxGroup) flush();
		if (!group.length) first = s.n;
		groupTitle ||= s.title;
		group.push(block); size += block.length; last = s.n;
	}
	flush();
	return { markdown: out.join('\n\n') + '\n', images, tables, slides: slides.length };
}
