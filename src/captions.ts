// Pro captions: a paragraph that starts with "Figure:" or "Table:" becomes a Word caption with a SEQ field,
// so Word numbers it and can build a list of figures or tables. Pure functions, testable without Obsidian.

export type CaptionLabel = "Figure" | "Table";

export interface Caption {
	label: CaptionLabel;
	/** Caption text without the label and without any number the author typed. */
	text: string;
}

export interface CaptionSettings {
	captions: boolean;
}

type Properties = Record<string, unknown> | null | undefined;

const CAPTION = /^(figure|table)[ \t]*\d*[ \t]*[:.][ \t]+(\S[\s\S]*)$/i;

/**
 * Reads a caption from the start of a paragraph. "Figure: Sunset", "Figure 3: Sunset" and "Table. Prices"
 * all count, and a number the author typed is dropped because Word numbers the caption itself.
 * Returns null for anything else, including "Figure skating is fun".
 */
export function parseCaption(text: string): Caption | null {
	const m = CAPTION.exec(text.trim());
	if (!m) return null;
	const label: CaptionLabel = (m[1] ?? "").toLowerCase() === "table" ? "Table" : "Figure";
	return { label, text: (m[2] ?? "").trim() };
}

/** Whether captions are on for one export: the setting, or a `docx-captions` property of true or false for one note. */
export function resolveCaptions(props: Properties, s: CaptionSettings): boolean {
	const value = props?.["docx-captions"];
	if (value === true || value === "true") return true;
	if (value === false || value === "false") return false;
	return s.captions;
}
