import { describe, expect, it } from "vitest";
import JSZip from "jszip";
import { buildDocx, buildManuscript, BuildOptions } from "../src/docx-builder";
import { parseCaption, resolveCaptions } from "../src/captions";
import { cleanSetting, DEFAULT_SETTINGS, migrateSettings } from "../src/settings";
import { prepare } from "../src/markdown";

const opts: BuildOptions = { title: null, fontFamily: "Calibri", fontSize: 11, pageSize: "A4", templateStylesXml: null, pageNumbers: false, captions: true };
const noAssets = { load: async () => null };
const note = (title: string, body: string) => ({ title, prepared: prepare(body, true), assets: noAssets });

async function parts(data: ArrayBuffer) {
	const zip = await JSZip.loadAsync(data);
	const read = async (n: string) => (await zip.file(n)?.async("string")) ?? "";
	return { doc: await read("word/document.xml"), styles: await read("word/styles.xml") };
}
/** Each SEQ field with its instruction and cached number. */
function seqs(doc: string) {
	return [...doc.matchAll(/<w:fldSimple w:instr="([^"]*)"[^>]*>([\s\S]*?)<\/w:fldSimple>/g)].map((m) => ({
		instr: (m[1] ?? "").trim(),
		cached: [...(m[2] ?? "").matchAll(/<w:t[^>]*>([^<]*)<\/w:t>/g)].map((t) => t[1]).join(""),
	}));
}
const captionTexts = (doc: string) =>
	[...doc.matchAll(/<w:p>((?:(?!<\/w:p>)[\s\S])*?<w:pStyle w:val="Caption"\/>[\s\S]*?)<\/w:p>/g)].map((m) =>
		[...(m[1] ?? "").matchAll(/<w:t[^>]*>([^<]*)<\/w:t>/g)].map((t) => t[1]).join(""),
	);

describe("parseCaption", () => {
	it("reads Figure and Table captions with or without a typed number", () => {
		expect(parseCaption("Figure: Sunset")).toEqual({ label: "Figure", text: "Sunset" });
		expect(parseCaption("figure 3: Sunset over *the* bay")).toEqual({ label: "Figure", text: "Sunset over *the* bay" });
		expect(parseCaption("Table. Prices")).toEqual({ label: "Table", text: "Prices" });
		expect(parseCaption("TABLE 12.  Prices in euro")).toEqual({ label: "Table", text: "Prices in euro" });
	});
	it("ignores ordinary sentences", () => {
		expect(parseCaption("Figure skating is fun")).toBeNull();
		expect(parseCaption("Tables are useful: really")).toBeNull();
		expect(parseCaption("Figure:")).toBeNull();
		expect(parseCaption("See Figure: 1")).toBeNull();
	});
});

describe("resolveCaptions", () => {
	it("uses the setting and lets docx-captions override it per note", () => {
		expect(resolveCaptions(null, { captions: false })).toBe(false);
		expect(resolveCaptions({ "docx-captions": true }, { captions: false })).toBe(true);
		expect(resolveCaptions({ "docx-captions": "false" }, { captions: true })).toBe(false);
		expect(resolveCaptions({ "docx-captions": "maybe" }, { captions: true })).toBe(true);
	});
});

describe("settings", () => {
	it("is off by default and cleaned to a boolean", () => {
		expect(DEFAULT_SETTINGS.captions).toBe(false);
		expect(cleanSetting("captions", "yes")).toBe(false);
		expect(cleanSetting("captions", true)).toBe(true);
		expect(migrateSettings({ captions: true }).captions).toBe(true);
		expect(migrateSettings({}).captions).toBe(false);
	});
});

describe("caption export", () => {
	const MD = "Intro text\n\nFigure: A red square\n\nTable: Prices\n\n| A | B |\n|---|---|\n| 1 | 2 |\n\nFigure 9: Second *figure*\n\nTable. Second table\n\nFigure skating is fun";
	it("writes Caption paragraphs with SEQ fields numbered per label", async () => {
		const { doc, styles } = await parts(await buildDocx(prepare(MD, true), opts, noAssets));
		expect(seqs(doc)).toEqual([
			{ instr: "SEQ Figure \\* ARABIC", cached: "1" },
			{ instr: "SEQ Table \\* ARABIC", cached: "1" },
			{ instr: "SEQ Figure \\* ARABIC", cached: "2" },
			{ instr: "SEQ Table \\* ARABIC", cached: "2" },
		]);
		expect(captionTexts(doc)).toEqual(["Figure 1: A red square", "Table 1: Prices", "Figure 2: Second figure", "Table 2: Second table"]);
		expect(doc).toContain("Figure skating is fun");
		expect(styles).toContain('w:styleId="Caption"');
		// Table captions sit above the table and stay with it.
		expect(doc).toMatch(/<w:keepNext\/>/);
	});
	it("leaves captions as plain text when off", async () => {
		const { doc } = await parts(await buildDocx(prepare(MD, true), { ...opts, captions: false }, noAssets));
		expect(seqs(doc)).toEqual([]);
		expect(doc).toContain("Figure: A red square");
	});
	it("keeps a template's own Caption style", async () => {
		const template = '<w:styles xmlns:w="x"><w:style w:type="paragraph" w:styleId="Caption"><w:name w:val="caption"/></w:style></w:styles>';
		const { styles } = await parts(await buildDocx(prepare(MD, true), { ...opts, templateStylesXml: template }, noAssets));
		expect(styles.match(/w:styleId="Caption"/g)?.length ?? 0).toBeLessThanOrEqual(1);
	});
	it("keeps numbering going across the notes of a compiled folder", async () => {
		const { doc } = await parts(await buildManuscript([note("One", "Figure: First\n\nTable: T one"), note("Two", "Figure: Second\n\nTable: T two")], opts));
		expect(seqs(doc).map((s) => `${s.instr.split(" ")[1]}${s.cached}`)).toEqual(["Figure1", "Table1", "Figure2", "Table2"]);
		expect(captionTexts(doc)).toEqual(["Figure 1: First", "Table 1: T one", "Figure 2: Second", "Table 2: T two"]);
	});
	it("does not turn list items or quotes into captions", async () => {
		const { doc } = await parts(await buildDocx(prepare("- Figure: in a list\n\n> Table: in a quote", true), opts, noAssets));
		expect(seqs(doc)).toEqual([]);
	});
});
