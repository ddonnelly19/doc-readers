// Visio -> markdown: shape text per page. Accepts a .vsdx, or a .zip holding .vsdx and/or Visio XML (.vdx) files
// (ServiceNow publishes process flows as zips with Svg/Vdx/PDF/Png copies). Connectors, shape geometry and
// legacy binary .vsd files are not read.
import { unzipSync, strFromU8 } from 'fflate';

const decode = (s: string) => s.replace(/&lt;/g, '<').replace(/&gt;/g, '>').replace(/&quot;/g, '"').replace(/&apos;/g, "'")
	.replace(/&#(\d+);/g, (_, n) => String.fromCodePoint(Number(n))).replace(/&amp;/g, '&');

/** Shape text in a page's XML, consecutive repeats removed. */
function shapeTexts(xml: string): string[] {
	const texts: string[] = [];
	for (const m of xml.matchAll(/<Text\b[^>]*>([\s\S]*?)<\/Text>/g)) {
		const t = decode(m[1].replace(/<[^>]+>/g, ' ')).replace(/\s+/g, ' ').trim();
		if (t && texts[texts.length - 1] !== t) texts.push(t);
	}
	return texts;
}

const section = (label: string, page: string, texts: string[]) =>
	texts.length ? `## ${label} - ${page}\n\n${texts.map(t => `- ${t}`).join('\n')}` : '';

function vsdx(buf: Uint8Array, label: string): string[] {
	const z = unzipSync(buf, { filter: f => /^visio\/pages\/(pages\.xml|page\d+\.xml)$/.test(f.name) });
	const names = [...(z['visio/pages/pages.xml'] ? strFromU8(z['visio/pages/pages.xml']) : '').matchAll(/<Page\b[^>]*\bName="([^"]*)"/g)].map(m => decode(m[1]));
	const files = Object.keys(z).filter(f => /page\d+\.xml$/.test(f)).sort((a, b) => parseInt(a.replace(/\D/g, '')) - parseInt(b.replace(/\D/g, '')));
	return files.map((f, i) => section(label, names[i] || `page ${i + 1}`, shapeTexts(strFromU8(z[f])))).filter(Boolean);
}

/** Visio 2003 XML (.vdx): one <Page> element per page. */
function vdx(xml: string, label: string): string[] {
	return (xml.match(/<Page\b[\s\S]*?<\/Page>/g) ?? []).map((page, i) =>
		section(label, decode(/<Page\b[^>]*\bName="([^"]*)"/.exec(page)?.[1] ?? '') || `page ${i + 1}`, shapeTexts(page))).filter(Boolean);
}

export function visioToMarkdown(buf: Uint8Array): { markdown: string; images: number; tables: number; diagrams: number; skipped: string[] } {
	const sections: string[] = [], skipped: string[] = [];
	let diagrams = 0;
	const z = unzipSync(buf);
	const base = (name: string) => name.replace(/\.\w+$/, '').split('/').pop()!;
	if (z['visio/pages/pages.xml']) { diagrams++; sections.push(...vsdx(buf, 'Diagram')); }
	else for (const [name, data] of Object.entries(z)) {
		if (name.startsWith('__MACOSX')) continue;
		if (/\.vdx$/i.test(name)) { diagrams++; sections.push(...vdx(strFromU8(data), base(name))); }
		else if (/\.vsdx$/i.test(name)) { diagrams++; sections.push(...vsdx(data, base(name))); }
		else if (/\.vsd$/i.test(name)) skipped.push(name);
	}
	return { markdown: sections.join('\n\n') + '\n', images: 0, tables: 0, diagrams, skipped };
}
