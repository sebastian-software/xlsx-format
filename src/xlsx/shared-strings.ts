import type { WorksheetCellBudget } from "../utils/worksheet-budget.js";
import { elementText, firstElement, scanElements, scanTags } from "../xml/scan.js";
import { XlsxError } from "../errors.js";
import { parseXmlTag, XML_HEADER } from "../xml/parser.js";
import { unescapeXml, escapeXml, escapeHtml } from "../xml/escape.js";
import { writeXmlElement } from "../xml/writer.js";
import { XMLNS_main } from "../xml/namespaces.js";
import type { XmlLimitOptions } from "../xml/limits.js";
import {
	assertXmlCountWithinLimit,
	assertXmlPartLimits,
	DEFAULT_MAX_SHARED_STRING_ITEMS,
	xmlOptionLimit,
} from "../xml/limits.js";

type SstParseOptions = XmlLimitOptions & { cellHTML?: boolean };

/** A single string entry from the shared string table */
export interface XLString {
	/** Plain text content */
	t: string;
	/** Raw rich-text XML */
	r?: string;
	/** HTML representation */
	h?: string;
	/** Style/font properties for rich text */
	s?: any;
}

/** Shared String Table - an array of XLString entries with total/unique counts */
export interface SST extends Array<XLString> {
	Count?: number;
	Unique?: number;
}

/** Parse rich-text run properties (<rPr>) into a font descriptor object */
function parseRunProperties(rpr: string, opts?: SstParseOptions): Record<string, any> {
	const font: Record<string, any> = {};
	const matches = Array.from(scanTags(rpr), ({ start, end }) => rpr.slice(start, end));
	let pass = false;
	if (matches) {
		for (let i = 0; i < matches.length; ++i) {
			const parsedTag = parseXmlTag(matches[i], undefined, undefined, opts);
			switch ((parsedTag[0] as string).replace(/<\w*:/g, "<")) {
				case "<condense":
				case "<extend":
				case "<charset":
					break;
				// Note: intentional fall-through from <shadow with no val to <shadow/>
				case "<outline":
				case "<outline>":
				case "<outline/>":
					font.outline = parsedTag.val !== "0";
					break;
				case "<shadow":
					if (!parsedTag.val) {
						break;
					}
				case "<shadow>":
				case "<shadow/>":
					font.shadow = 1;
					break;
				case "</shadow>":
					break;
				case "<rFont":
					font.name = parsedTag.val;
					break;
				case "<sz":
					font.sz = parsedTag.val;
					break;
				// Note: intentional fall-through from <strike with no val to <strike/>
				case "<strike":
					if (!parsedTag.val) {
						break;
					}
				case "<strike>":
				case "<strike/>":
					font.strike = 1;
					break;
				case "</strike>":
					break;
				// Underline: various styles (double, singleAccounting, doubleAccounting)
				case "<u":
					if (!parsedTag.val) {
						break;
					}
					switch (parsedTag.val) {
						case "double":
							font.uval = "double";
							break;
						case "singleAccounting":
							font.uval = "single-accounting";
							break;
						case "doubleAccounting":
							font.uval = "double-accounting";
							break;
					}
				// Intentional fall-through: set underline flag
				case "<u>":
				case "<u/>":
					font.u = 1;
					break;
				case "</u>":
					break;
				// Bold: val="0" means explicitly not bold
				case "<b":
					if (parsedTag.val === "0") {
						break;
					}
				case "<b>":
				case "<b/>":
					font.b = 1;
					break;
				case "</b>":
					break;
				// Italic: val="0" means explicitly not italic
				case "<i":
					if (parsedTag.val === "0") {
						break;
					}
				case "<i>":
				case "<i/>":
					font.i = 1;
					break;
				case "</i>":
					break;
				case "<color":
					if (parsedTag.rgb) {
						// Strip the alpha channel prefix (first 2 hex chars) from ARGB
						font.color = parsedTag.rgb.slice(2, 8);
					}
					break;
				case "<color>":
				case "<color/>":
				case "</color>":
					break;
				case "<family":
					font.family = parsedTag.val;
					break;
				case "<vertAlign":
					font.valign = parsedTag.val;
					break;
				case "<scheme":
					break;
				// Skip extension lists
				case "<extLst":
				case "<extLst>":
				case "</extLst>":
					break;
				case "<ext":
					pass = true;
					break;
				case "</ext>":
					pass = false;
					break;
				default:
					// charCodeAt(1) !== 47 means it's not a closing tag (not '/')
					if ((parsedTag[0] as string).charCodeAt(1) !== 47 && !pass) {
						throw new XlsxError("UNSUPPORTED", "Unrecognized rich format " + parsedTag[0]);
					}
			}
		}
	}
	return font;
}

/** Remove disjoint elements, preserving all other text. */
function removeElements(xml: string, name: string): string {
	const chunks: string[] = [];
	let offset = 0;
	for (const element of scanElements(xml, name)) {
		chunks.push(xml.slice(offset, element.start));
		offset = element.end;
	}
	chunks.push(xml.slice(offset));
	return chunks.join("");
}

/** Parse a single rich-text run (<r>) element, extracting text and optional style */
function parseRichTextRun(r: string, opts?: SstParseOptions): { t: string; v: string; s?: any } {
	const textMatch = elementText(r, "t");
	if (!textMatch) {
		return { t: "s", v: "" };
	}
	const runObj: any = { t: "s", v: unescapeXml(textMatch) };
	// Parse run properties (font/style) if present
	const rpr = elementText(r, "rPr");
	if (rpr) {
		runObj.s = parseRunProperties(rpr, opts);
	}
	return runObj;
}

/** Split rich-text XML into individual runs and parse each one */
function parseRichTextRuns(rs: string, opts?: SstParseOptions): { t: string; v: string; s?: any }[] {
	return Array.from(scanElements(rs, "r"), (run) =>
		parseRichTextRun(rs.slice(run.contentStart, run.contentEnd), opts),
	).filter((run) => run.v);
}

/** Convert an array of parsed rich-text runs into an HTML string */
function richTextToHtml(rs: { t: string; v: string; s?: any }[]): string {
	return rs
		.map((r) => {
			if (!r.v) {
				return "";
			}
			const intro: string[] = [];
			const outro: string[] = [];
			if (r.s) {
				const font = r.s;
				const style: string[] = [];
				if (font.u) {
					style.push("text-decoration: underline;");
				}
				if (font.uval) {
					style.push("text-underline-style:" + font.uval + ";");
				}
				const fontSize = Number(font.sz);
				if (Number.isFinite(fontSize) && fontSize > 0) {
					style.push("font-size:" + fontSize + "pt;");
				}
				if (font.outline) {
					style.push("text-effect: outline;");
				}
				if (font.shadow) {
					style.push("text-shadow: auto;");
				}
				intro.push('<span style="' + style.join("") + '">');
				if (font.b) {
					intro.push("<b>");
					outro.unshift("</b>");
				}
				if (font.i) {
					intro.push("<i>");
					outro.unshift("</i>");
				}
				if (font.strike) {
					intro.push("<s>");
					outro.unshift("</s>");
				}
				// Map OOXML vertical alignment names to HTML elements
				let align = "";
				if (font.valign === "superscript" || font.valign === "super") {
					align = "sup";
				} else if (font.valign === "subscript") {
					align = "sub";
				}
				if (align) {
					intro.push("<" + align + ">");
					outro.unshift("</" + align + ">");
				}
				outro.push("</span>");
			}
			return intro.join("") + escapeHtml(r.v) + outro.join("");
		})
		.join("");
}

const runProperties = new Set([
	"condense",
	"extend",
	"outline",
	"shadow",
	"rFont",
	"sz",
	"strike",
	"u",
	"b",
	"i",
	"color",
	"family",
	"charset",
	"vertAlign",
	"scheme",
]);

function isRichTextChild(name: string, parent: string | undefined): boolean {
	switch (parent) {
		case undefined:
			return name === "t" || name === "r" || name === "rPh" || name === "phoneticPr";
		case "r":
			return name === "rPr" || name === "t";
		case "rPh":
			return name === "t";
		case "rPr":
			return runProperties.has(name);
		default:
			return false;
	}
}

function isRichTextAttribute(element: string, attribute: string): boolean {
	if (element === "t") {
		return attribute === "xml:space";
	}
	if (element === "rPh") {
		return attribute === "sb" || attribute === "eb";
	}
	if (element === "phoneticPr") {
		return ["fontId", "type", "alignment"].includes(attribute);
	}
	if (element === "color") {
		return ["auto", "rgb", "indexed", "theme", "tint"].includes(attribute);
	}
	return runProperties.has(element) && attribute === "val";
}

/** Rebuild a rich-text fragment from the supported SpreadsheetML elements and attributes. */
export function safeRichTextXml(xml: unknown, text: string): string | undefined {
	if (typeof xml !== "string" || !xml) {
		return;
	}
	const stack: string[] = [];
	const pieces: string[] = [];
	const attributes = /\s+([A-Za-z:]+)\s*=\s*(?:"([^"<]*)"|'([^'<]*)')/y;
	let offset = 0;
	for (const tag of scanTags(xml)) {
		const parent = stack.at(-1);
		const between = xml.slice(offset, tag.start);
		if (between.includes("<") || (parent !== "t" && between.trim())) {
			return;
		}
		pieces.push(parent === "t" ? escapeXml(unescapeXml(between)) : between);
		const rawTag = xml.slice(tag.start, tag.end);
		const nameEnd = rawTag.search(/[\s/>]/);
		if (tag.closing) {
			if (stack.pop() !== tag.name || !/^<\/[\w:.-]+\s*>$/.test(rawTag)) {
				return;
			}
			pieces.push("</" + tag.name + ">");
		} else {
			if (!isRichTextChild(tag.name, parent)) {
				return;
			}
			attributes.lastIndex = nameEnd;
			const attrs: Record<string, string> = {};
			let end = nameEnd;
			let attr: RegExpExecArray | null;
			while ((attr = attributes.exec(rawTag))) {
				const [, name, doubleQuoted, singleQuoted] = attr;
				if (!isRichTextAttribute(tag.name, name) || Object.hasOwn(attrs, name)) {
					return;
				}
				attrs[name] = unescapeXml(doubleQuoted ?? singleQuoted);
				end = attributes.lastIndex;
			}
			if (!/^\s*\/?>$/.test(rawTag.slice(end))) {
				return;
			}
			const element = writeXmlElement(tag.name, null, attrs);
			pieces.push(tag.selfClosing ? element : element.slice(0, -2) + ">");
			if (!tag.selfClosing) {
				stack.push(tag.name);
			}
		}
		offset = tag.end;
	}
	if (stack.length || xml.slice(offset).trim() || !pieces.length) {
		return;
	}
	const normalized = pieces.join("");
	if (parseStringItem(normalized, { cellHTML: false }).t === text) {
		return normalized;
	}
}

/**
 * Parse a single string item (<si>) from the shared string table.
 * Handles both plain text (<t>) and rich text (<r>) formats.
 */
export function parseStringItem(x: string, opts?: SstParseOptions): XLString {
	const html = opts ? opts.cellHTML !== false : true;
	const result: any = {};
	if (!x) {
		return { t: "" };
	}

	if (x.startsWith("<t>") && x.endsWith("</t>") && x.indexOf("<", 3) === x.length - 4) {
		// Common fast path: plain <t>...</t> without attributes or namespace prefix
		result.t = unescapeXml(x.slice(3, -4), true);
		result.r = x;
		if (html) {
			result.h = escapeHtml(result.t);
		}
		return result;
	}

	const text = firstElement(x, "t");
	if (text && !x.slice(0, text.start).trim()) {
		result.t = unescapeXml(x.slice(text.contentStart, text.contentEnd), true);
		result.r = x;
		if (html) {
			result.h = escapeHtml(result.t);
		}
	} else if (firstElement(x, "r")) {
		result.r = x;
		const stripped = removeElements(x, "rPh");
		result.t = Array.from(scanElements(stripped, "t"), (element) =>
			unescapeXml(stripped.slice(element.contentStart, element.contentEnd), true),
		).join("");
		if (html) {
			result.h = richTextToHtml(parseRichTextRuns(stripped, opts));
		}
	} else {
		result.t = "";
	}
	return result;
}

/**
 * Parse the Shared String Table (SST) XML into an array of string entries.
 *
 * The SST is a deduplicated table of all string values used across the workbook.
 * Each cell with type "s" references an index into this table.
 *
 * @param data - Raw XML string of sharedStrings.xml
 * @param opts - Options controlling HTML generation (cellHTML)
 * @param skipPartLimitCheck - Internal flag when caller already checked part limits
 * @returns Array of parsed string entries with Count and Unique metadata
 */
export function parseSstXml(data: string, opts?: SstParseOptions, skipPartLimitCheck?: boolean): SST {
	const strings: SST = [];
	if (!data) {
		return strings;
	}
	if (!skipPartLimitCheck) {
		assertXmlPartLimits("sharedStrings.xml", data, opts);
	}

	// Fast linear scan for standard unprefixed <sst>...<si>...</si>...</sst> without comments/CDATA
	if (data.indexOf("<!--") === -1 && data.indexOf("<![CDATA[") === -1) {
		const sstStart = data.indexOf("<sst");
		if (sstStart !== -1) {
			const afterName = data.charCodeAt(sstStart + 4);
			if (afterName === 62 || afterName <= 32 || afterName === 47) {
				const sstTagEnd = data.indexOf(">", sstStart + 4);
				if (sstTagEnd !== -1) {
					const maxSharedStringItems = xmlOptionLimit(
						opts?.maxSharedStringItems,
						DEFAULT_MAX_SHARED_STRING_ITEMS,
						"maxSharedStringItems",
					);
					const selfClosing = data.charCodeAt(sstTagEnd - 1) === 47;
					const sstClose = selfClosing ? sstTagEnd + 1 : data.indexOf("</sst>", sstTagEnd + 1);
					if (sstClose !== -1 && data.indexOf("<sstItem", sstTagEnd + 1) === -1) {
						let pos = sstTagEnd + 1;
						let fallback = false;
						while (pos < sstClose) {
							const open = data.indexOf("<", pos);
							if (open === -1 || open >= sstClose) {
								break;
							}
							if (
								data.charCodeAt(open + 1) === 115 &&
								data.charCodeAt(open + 2) === 105 &&
								(data.charCodeAt(open + 3) === 62 ||
									data.charCodeAt(open + 3) <= 32 ||
									data.charCodeAt(open + 3) === 47)
							) {
								const tagEnd = data.indexOf(">", open + 3);
								if (tagEnd === -1 || tagEnd >= sstClose) {
									fallback = true;
									break;
								}
								assertXmlCountWithinLimit(
									"shared string item",
									strings.length + 1,
									maxSharedStringItems,
								);
								if (data.charCodeAt(tagEnd - 1) === 47) {
									strings.push({ t: "" });
									pos = tagEnd + 1;
								} else {
									const close = data.indexOf("</si>", tagEnd + 1);
									if (close === -1 || close > sstClose) {
										fallback = true;
										break;
									}
									const bodyStart = tagEnd + 1;
									// Ultra-fast path for <si><t>...</t></si>
									if (
										close - bodyStart >= 7 &&
										data.charCodeAt(bodyStart) === 60 &&
										data.charCodeAt(bodyStart + 1) === 116 &&
										data.charCodeAt(bodyStart + 2) === 62 &&
										data.endsWith("</t>", close) &&
										data.indexOf("<", bodyStart + 3) === close - 4
									) {
										const raw = data.slice(bodyStart, close);
										const text = unescapeXml(data.slice(bodyStart + 3, close - 4), true);
										if (opts ? opts.cellHTML !== false : true) {
											strings.push({ t: text, r: raw, h: escapeHtml(text) });
										} else {
											strings.push({ t: text, r: raw });
										}
									} else {
										strings.push(parseStringItem(data.slice(bodyStart, close).trim(), opts));
									}
									pos = close + 5;
								}
							} else {
								// Prefixed or unexpected element -> fall back to full scanner
								if (data.charCodeAt(open + 1) !== 47 && data.charCodeAt(open + 1) !== 63) {
									const colon = data.indexOf(":", open + 1);
									const gt = data.indexOf(">", open + 1);
									if (colon !== -1 && colon < gt) {
										fallback = true;
										break;
									}
								}
								const gt = data.indexOf(">", open + 1);
								if (gt === -1 || gt >= sstClose) {
									break;
								}
								pos = gt + 1;
							}
						}
						if (!fallback) {
							const tag = parseXmlTag(data.slice(sstStart, sstTagEnd + 1), undefined, undefined, opts);
							strings.Count = tag.count;
							strings.Unique = tag.uniquecount;
							return strings;
						}
						strings.length = 0;
					}
				}
			}
		}
	}

	for (const sst of scanTags(data)) {
		if (sst.name !== "sst" || sst.closing) {
			continue;
		}
		const body = sst.selfClosing ? "" : data.slice(sst.end);
		const maxSharedStringItems = xmlOptionLimit(
			opts?.maxSharedStringItems,
			DEFAULT_MAX_SHARED_STRING_ITEMS,
			"maxSharedStringItems",
		);
		for (const item of scanElements(body, ["si", "sstItem"], false, "sst")) {
			assertXmlCountWithinLimit("shared string item", strings.length + 1, maxSharedStringItems);
			strings.push(parseStringItem(body.slice(item.contentStart, item.contentEnd).trim(), opts));
		}
		const tag = parseXmlTag(data.slice(sst.start, sst.end), undefined, undefined, opts);
		strings.Count = tag.count;
		strings.Unique = tag.uniquecount;
		break;
	}
	return strings;
}

/** Matches strings with leading/trailing whitespace or internal whitespace chars that need xml:space="preserve" */
const straywsregex = /^\s|\s$|[\t\n\r]/;

/**
 * Write the Shared String Table (SST) as XML.
 *
 * @param sst - Array of string entries to serialize
 * @param opts - Options; bookSST must be true to produce output
 * @returns Complete sharedStrings.xml string, or empty string if bookSST is false
 */
export function writeSstXml(sst: SST, opts: { bookSST?: boolean; outputBudget?: WorksheetCellBudget }): string {
	if (!opts.bookSST) {
		return "";
	}
	const lines: string[] = [];
	const append = (part: string): void => {
		opts.outputBudget?.charge("XLSX output character", part.length);
		lines.push(part);
	};
	append(XML_HEADER);
	append(
		writeXmlElement("sst", null, {
			xmlns: XMLNS_main[0],
			count: String(sst.Count),
			uniqueCount: String(sst.Unique),
		}),
	);
	for (let i = 0; i !== sst.length; ++i) {
		if (sst[i] == null) {
			continue;
		}
		const entry = sst[i];
		opts.outputBudget?.check(
			"XLSX shared string character",
			Math.max(
				typeof entry.t === "string" ? entry.t.length : 0,
				typeof entry.r === "string" ? entry.r.length : 0,
			),
		);
		let sitag = "<si>";
		const richText = safeRichTextXml(entry.r, entry.t ?? "");
		if (richText !== undefined) {
			sitag += richText;
		} else {
			sitag += "<t";
			if (!entry.t) {
				entry.t = "";
			}
			if (typeof entry.t !== "string") {
				entry.t = String(entry.t);
			}
			// Add xml:space="preserve" for strings with significant whitespace
			if (entry.t.match(straywsregex)) {
				sitag += ' xml:space="preserve"';
			}
			sitag += ">" + escapeXml(entry.t) + "</t>";
		}
		sitag += "</si>";
		append(sitag);
	}
	if (lines.length > 2) {
		append("</sst>");
		// Convert self-closing <sst .../> to opening tag <sst ...>
		lines[1] = lines[1].replace("/>", ">");
	}
	return lines.join("");
}
