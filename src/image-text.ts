// Picture-text hook shared by the docx and pptx readers. The caller supplies the lookup (for example from its own OCR results);
// this library holds no image index and imports nothing from any corpus.

/** Returns recognised text for a media path inside the document (e.g. "ppt/media/image3.png"), or "". */
export type ImageText = (mediaPath: string) => string;

/** One line of at most `max` characters: lines joined with " | ". */
export const flatten = (t: string, max = 400) => {
	const s = t.split('\n').map(l => l.trim()).filter(Boolean).join(' | ');
	return s.length > max ? s.slice(0, max).replace(/\s+\S*$/, '') + ' ...' : s;
};
