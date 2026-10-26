// PDF -> markdown via pdfjs-dist: lines rebuilt from item positions; headings guessed from font size
// (clearly larger than the body size). Tables and diagrams are not reconstructed.
import { getDocument } from 'pdfjs-dist/legacy/build/pdf.mjs';

export async function pdfToMarkdown(buf: Uint8Array): Promise<{ markdown: string; pages: number; images: number; tables: number }> {
	const pdf = await getDocument({ data: new Uint8Array(buf), useSystemFonts: true, verbosity: 0 }).promise;
	const pages: { size: number; text: string }[][] = [];
	const sizes = new Map<number, number>();
	for (let p = 1; p <= pdf.numPages; p++) {
		const content = await (await pdf.getPage(p)).getTextContent();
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
	const body = [...sizes].sort((a, b) => b[1] - a[1])[0]?.[0] ?? 10;
	const out: string[] = [];
	for (const pg of pages) for (const l of pg) {
		if (l.size >= body * 1.5) out.push(`\n# ${l.text}\n`);
		else if (l.size >= body * 1.2) out.push(`\n## ${l.text}\n`);
		else out.push(l.text);
	}
	return { markdown: out.join('\n').replace(/\n{3,}/g, '\n\n') + '\n', pages: pdf.numPages, images: 0, tables: 0 };
}
