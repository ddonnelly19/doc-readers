// PDF -> markdown via pdfjs-dist: lines rebuilt from item positions; headings guessed from font size
// (clearly larger than the body size). Link annotations are listed at the end with the text under them.
// Tables and diagrams are not reconstructed.
import { getDocument } from 'pdfjs-dist/legacy/build/pdf.mjs';

export async function pdfToMarkdown(buf: Uint8Array): Promise<{ markdown: string; pages: number; images: number; tables: number }> {
	const pdf = await getDocument({ data: new Uint8Array(buf), useSystemFonts: true, verbosity: 0 }).promise;
	const pages: { size: number; text: string }[][] = [];
	const sizes = new Map<number, number>();
	const links = new Map<string, { url: string; label: string }>(); // keyed by label + url, so two labels sharing a URL both show
	for (let p = 1; p <= pdf.numPages; p++) {
		const page = await pdf.getPage(p);
		const content = await page.getTextContent();
		for (const a of await page.getAnnotations()) {
			const url = a.subtype === 'Link' ? (a.url ?? a.unsafeUrl) : undefined;
			if (!url || !/^https?:/.test(url) || !a.rect) continue;
			const [x1, y1, x2, y2] = a.rect as number[];
			// Text sitting inside the link's rectangle is its label (the same label is often stored twice).
			const label = [...new Set((content.items as any[]).filter(it => it.str?.trim() && it.transform[4] >= x1 - 2 && it.transform[4] <= x2 && it.transform[5] >= y1 - 2 && it.transform[5] <= y2 + 2).map(it => it.str.trim()))].join(' ');
			links.set(`${label} ${url}`, { url, label });
		}
		const rows = new Map<number, { size: number; parts: { x: number; s: string }[] }>();
		for (const it of content.items as any[]) {
			if (!it.str?.trim()) continue;
			const y = Math.round(it.transform[5]), size = Math.round(Math.hypot(it.transform[2], it.transform[3]));
			const key = [...rows.keys()].find(k => Math.abs(k - y) <= 2) ?? y;
			const row = rows.get(key) ?? { size, parts: [] };
			row.size = Math.max(row.size, size);
			row.parts.push({ x: it.transform[4], s: it.str });
			rows.set(key, row);
			sizes.set(size, (sizes.get(size) ?? 0) + it.str.length);
		}
		pages.push([...rows].sort((a, b) => b[0] - a[0]).map(([, r]) => ({ size: r.size, text: r.parts.sort((a, b) => a.x - b.x).map(x => x.s).join(' ').replace(/\s+/g, ' ').trim() })));
	}
	// Drop running headers/footers (a line on over 40% of pages), bare page numbers, and table-of-contents leader lines.
	const seen = new Map<string, number>();
	for (const pg of pages) for (const t of new Set(pg.map(l => l.text.replace(/\d+/g, '#')))) seen.set(t, (seen.get(t) ?? 0) + 1);
	const noise = (t: string) => /^\d+$/.test(t) || /\.{5,}/.test(t) || (pages.length > 4 && (seen.get(t.replace(/\d+/g, '#')) ?? 0) > pages.length * 0.4);
	for (const pg of pages) pg.splice(0, pg.length, ...pg.filter(l => !noise(l.text)));
	// Body size = the commonest size among the lines that survive the noise filter. Counting every line would let a footer
	// repeated on each page (often the smallest text) win, and then every ordinary line would count as a heading.
	const kept = new Map<number, number>();
	for (const pg of pages) for (const l of pg) kept.set(l.size, (kept.get(l.size) ?? 0) + l.text.length);
	const body = [...(kept.size ? kept : sizes)].sort((a, b) => b[1] - a[1])[0]?.[0] ?? 10;
	const out: string[] = [];
	for (const pg of pages) for (const l of pg) {
		if (l.size >= body * 1.5) out.push(`\n# ${l.text}\n`);
		else if (l.size >= body * 1.2) out.push(`\n## ${l.text}\n`);
		else out.push(l.text);
	}
	if (links.size) out.push('\n## Links\n', ...[...links.values()].map(l => `- ${l.label ? `${l.label.replace(/[:\s]+$/, '')}: ` : ''}${l.url}`));
	return { markdown: out.join('\n').replace(/\n{3,}/g, '\n\n') + '\n', pages: pdf.numPages, images: 0, tables: 0 };
}
