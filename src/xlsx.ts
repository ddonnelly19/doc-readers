// .xlsx/.xlsm -> markdown: one section per sheet, rows as pipe tables in blocks of rowsPerBlock
// (header row repeated) so the chunker can split large sheets. Cached formula values are used; dates stay serial numbers.
// Charts, images, comments and hidden-sheet state are not read.
import { unzipSync, strFromU8 } from 'fflate';

const decode = (s: string) => s.replace(/&lt;/g, '<').replace(/&gt;/g, '>').replace(/&quot;/g, '"').replace(/&apos;/g, "'")
	.replace(/&#(\d+);/g, (_, n) => String.fromCodePoint(Number(n))).replace(/&amp;/g, '&');

const colIndex = (ref: string) => [...ref.replace(/\d+/g, '')].reduce((n, c) => n * 26 + c.charCodeAt(0) - 64, 0) - 1;
const textOf = (xml: string) => decode([...xml.matchAll(/<t[^>]*>([\s\S]*?)<\/t>/g)].map(m => m[1]).join(''));

export function xlsxToMarkdown(buf: Uint8Array, rowsPerBlock = 25): { markdown: string; images: number; tables: number; sheets: number } {
	const z = unzipSync(buf, { filter: f => /^xl\/(workbook\.xml|_rels\/workbook\.xml\.rels|sharedStrings\.xml|worksheets\/sheet\d+\.xml)$/.test(f.name) });
	const shared = z['xl/sharedStrings.xml']
		? (strFromU8(z['xl/sharedStrings.xml']).match(/<si>[\s\S]*?<\/si>|<si\/>/g) ?? []).map(textOf) : [];
	const rels = new Map([...strFromU8(z['xl/_rels/workbook.xml.rels']).matchAll(/<Relationship\b[^>]*>/g)]
		.map(m => [/Id="([^"]+)"/.exec(m[0])?.[1], /Target="([^"]+)"/.exec(m[0])?.[1]]));
	const sheets = [...strFromU8(z['xl/workbook.xml']).matchAll(/<sheet\b[^>]*>/g)].map(m => ({
		name: decode(/name="([^"]*)"/.exec(m[0])?.[1] ?? ''), target: rels.get(/r:id="([^"]+)"/.exec(m[0])?.[1])
	}));

	const out: string[] = [];
	let tables = 0;
	for (const sh of sheets) {
		const path = sh.target && 'xl/' + sh.target.replace(/^\/?(xl\/)?/, '');
		const xml = path && z[path] && strFromU8(z[path]);
		if (!xml) continue;
		const rows: string[][] = [];
		for (const row of xml.match(/<row\b[\s\S]*?<\/row>/g) ?? []) {
			const cells: string[] = [];
			for (const c of row.match(/<c\b[^>]*?(?:\/>|>[\s\S]*?<\/c>)/g) ?? []) {
				const ref = /\br="([A-Z]+\d+)"/.exec(c)?.[1], type = /\bt="(\w+)"/.exec(c)?.[1];
				const v = /<v>([\s\S]*?)<\/v>/.exec(c)?.[1];
				let val = '';
				if (type === 's' && v !== undefined) val = shared[Number(v)] ?? '';
				else if (type === 'inlineStr') val = textOf(c);
				else if (type === 'b') val = v === '1' ? 'TRUE' : 'FALSE';
				else if (v !== undefined) val = decode(v);
				val = val.replace(/\s+/g, ' ').trim().replace(/\|/g, '\\|');
				if (ref && val) cells[colIndex(ref)] = val;
			}
			if (cells.some(Boolean)) rows.push(Array.from(cells, c => c ?? ''));
		}
		if (!rows.length) continue;
		const width = Math.max(...rows.map(r => r.length));
		const fmt = (r: string[]) => `| ${[...r, ...Array(width - r.length).fill('')].join(' | ')} |`;
		const header = rows[0], rule = `| ${Array(width).fill('---').join(' | ')} |`;
		out.push(`## Sheet: ${sh.name}`);
		for (let i = 1; i < Math.max(rows.length, 2); i += rowsPerBlock) {
			tables++;
			out.push([fmt(header), rule, ...rows.slice(i, i + rowsPerBlock).map(fmt)].join('\n'));
		}
	}
	return { markdown: out.join('\n\n') + '\n', images: 0, tables, sheets: sheets.length };
}
