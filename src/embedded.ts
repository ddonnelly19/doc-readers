// Text from documents embedded inside docx/pptx/xlsx files (word|ppt|xl/embeddings/*): embedded workbooks, Word documents and
// presentations are converted with the normal extractors (recursively, to depth 2); OLE "Package" objects (small attached
// files such as .yml) get a best-effort text scrape; everything else (think-cell layouts, charts, images) is counted, not read.
import { createHash } from 'node:crypto';
import { unzipSync } from 'fflate';
import { docxToMarkdown } from './docx-to-md.ts';
import { pptxToMarkdown } from './pptx-to-md.ts';
import { xlsxToMarkdown } from './xlsx-to-md.ts';

const MAX_EMBEDDED_CHARS = 60_000;
const MAX_EMBEDDED_BYTES = 80 * 1024 * 1024;

export interface EmbeddedResult { markdown: string; extracted: number; skipped: number; }

/** Printable text runs in an OLE package, skipping the file-path header lines. Crude: no CFB parsing, so very large payloads may be incomplete. */
function packageText(bin: Uint8Array): { name: string; text: string } | undefined {
	const s = Buffer.from(bin).toString('latin1');
	if (!s.includes('OLE Package')) return undefined;
	const runs = [...s.matchAll(/[\t\r\n\x20-\x7e]{40,}/g)].map(m => m[0].trim()).filter(r => !/^[A-Za-z]:\\/.test(r));
	const name = /([\w .-]+\.\w{1,5})\u0000/.exec(s)?.[1] ?? 'package';
	return runs.length ? { name, text: runs.join('\n').replace(/\r/g, '') } : undefined;
}

/** Demote markdown headings by `by` levels (max h6) so embedded content nests under its own section. */
const demote = (md: string, by: number) => md.replace(/^(#{1,6}) /gm, (_, h) => '#'.repeat(Math.min(6, h.length + by)) + ' ');

export function embeddedMarkdown(buf: Uint8Array, depth = 0): EmbeddedResult {
	const out: string[] = [];
	let extracted = 0, skipped = 0;
	let z: Record<string, Uint8Array>;
	try { z = unzipSync(buf, { filter: f => /\/embeddings\/[^/]+$/.test(f.name) && f.originalSize <= MAX_EMBEDDED_BYTES }); } catch { return { markdown: '', extracted, skipped }; }
	const seen = new Set<string>();
	for (const [path, data] of Object.entries(z)) {
		const name = path.split('/').pop()!;
		const hash = createHash('md5').update(data).digest('hex');
		if (seen.has(hash)) continue; // the same object reused on several slides
		seen.add(hash);
		let md = '';
		try {
			if (/\.(xlsx|xlsm)$/i.test(name)) md = xlsxToMarkdown(data).markdown;
			else if (/\.docx$/i.test(name)) md = docxToMarkdown(data).markdown;
			else if (/\.pptx$/i.test(name)) md = pptxToMarkdown(data).markdown;
			else if (/\.bin$/i.test(name)) { const p = packageText(data); if (p) md = `*${p.name}*\n\n\`\`\`\n${p.text}\n\`\`\`\n`; }
			if (md && depth < 1 && /\.(xlsx|xlsm|docx|pptx)$/i.test(name)) md += embeddedMarkdown(data, depth + 1).markdown;
		} catch { md = ''; }
		if (!md.trim()) { skipped++; continue; }
		extracted++;
		if (md.length > MAX_EMBEDDED_CHARS) md = md.slice(0, MAX_EMBEDDED_CHARS) + '\n\n[truncated]\n';
		out.push(`## Embedded object: ${name}\n\n${demote(md.trim(), 2)}`);
	}
	return { markdown: out.length ? '\n' + out.join('\n\n') + '\n' : '', extracted, skipped };
}
