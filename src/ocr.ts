// OCR through the Windows built-in engine (ocr-windows.ps1): local, no downloads. Windows only.
import { spawn } from 'node:child_process';
import path from 'node:path';
import { fileURLToPath } from 'node:url';

export interface OcrOptions {
	/** powershell processes running at once (default 3). */
	workers?: number;
	/** Files per powershell process (default 15; 40 suits large image sets). */
	batch?: number;
	/** Called for each file as soon as it is read, so callers can stream results to disk. */
	onResult?: (r: { file: string; text: string; ms: number; error?: string }) => void;
}

// src/ when run from source, dist/ when built; the script sits beside this file in src/ and is copied to dist/ by the build.
const SCRIPT = path.join(path.dirname(fileURLToPath(import.meta.url)), 'ocr-windows.ps1');

function runWorker(files: string[], onResult: NonNullable<OcrOptions['onResult']>): Promise<void> {
	return new Promise((resolve, reject) => {
		const p = spawn('powershell', ['-NoProfile', '-File', SCRIPT, ...files], { stdio: ['ignore', 'pipe', 'inherit'] });
		let buf = '';
		p.on('error', reject);
		p.stdout.on('data', d => {
			buf += d;
			let i;
			while ((i = buf.indexOf('\n')) >= 0) {
				const line = buf.slice(0, i).trim(); buf = buf.slice(i + 1);
				if (line) try { onResult(JSON.parse(line)); } catch { /* ignore noise */ }
			}
		});
		p.on('close', () => resolve());
	});
}

/** Recognised text per file: { path: text }. Throws a clear error when not running on Windows. */
export async function ocrFiles(paths: string[], opts: OcrOptions = {}): Promise<Record<string, string>> {
	if (process.platform !== 'win32') throw new Error('ocrFiles needs Windows: it uses the built-in Windows OCR engine (Windows.Media.Ocr).');
	const workers = Math.max(1, opts.workers ?? 3), size = Math.max(1, opts.batch ?? 15);
	const out: Record<string, string> = {};
	const batches: string[][] = [];
	for (let i = 0; i < paths.length; i += size) batches.push(paths.slice(i, i + size));
	let next = 0;
	await Promise.all(Array.from({ length: Math.min(workers, batches.length) }, async () => {
		while (next < batches.length) {
			await runWorker(batches[next++], r => { out[r.file] = r.text ?? ''; opts.onResult?.(r); });
		}
	}));
	return out;
}
