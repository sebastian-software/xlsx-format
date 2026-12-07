import { elementText, firstElement, scanElements, scanTags } from "../xml/scan.js";
import {
	DEFAULT_MAX_IMPORT_CELLS,
	WorksheetCellBudget,
	XLSX_MAX_COLUMNS,
	XLSX_MAX_ROWS,
} from "../utils/worksheet-budget.js";
import { parseXmlTag, XML_HEADER } from "../xml/parser.js";
import { unescapeXml, escapeXml } from "../xml/escape.js";
import { writeXmlTag, writeXmlElement } from "../xml/writer.js";
import { XMLNS_main, XMLNS } from "../xml/namespaces.js";
import { decodeCell, decodeWorksheetCell, encodeCell, encodeRange, safeDecodeRange } from "../utils/cell.js";
import type { WorkSheet } from "../types.js";

const SPARSE_CELL_REF_RE = /^[A-Z]{1,3}[1-9]\d*$/;

/**
 * Collect cell comments for serialization without mutating the worksheet.
 *
 * Iterating the materialized cells avoids expanding a large worksheet range merely
 * to discover comments.  The copied comment arrays also isolate the public `cell.c`
 * objects from the IDs assigned while writing threaded comments.
 */
export function collectCellComments(sheet: WorkSheet, budget?: WorksheetCellBudget): [string, any[]][] {
	const out: [string, any[]][] = [];
	const pushComments = (ref: string, cell: any): void => {
		budget?.charge("worksheet comment", cell.c.length);
		const comments = cell.c.map((comment: any) => ({ ...comment }));
		if (cell.c.hidden != null) {
			comments.hidden = cell.c.hidden;
		}
		out.push([ref, comments]);
	};

	const denseRows = (sheet as any)["!data"] as any[] | undefined;
	if (denseRows != null) {
		const scanDenseRow = (rowIndex: number, row: any[]): void => {
			if (row.length <= 1024) {
				for (let columnIndex = 0; columnIndex < row.length; ++columnIndex) {
					const cell = row[columnIndex];
					if (!cell) {
						continue;
					}
					budget?.charge("worksheet comment scan cell", 1);
					if (Array.isArray(cell.c) && cell.c.length > 0) {
						pushComments(encodeCell({ r: rowIndex, c: columnIndex }), cell);
					}
				}
			} else {
				for (const columnKey of Object.keys(row)) {
					const columnIndex = Number(columnKey);
					if (
						!Number.isInteger(columnIndex) ||
						String(columnIndex) !== columnKey ||
						columnIndex < 0 ||
						columnIndex >= XLSX_MAX_COLUMNS
					) {
						continue;
					}
					const cell = row[columnIndex];
					if (!cell) {
						continue;
					}
					budget?.charge("worksheet comment scan cell", 1);
					if (Array.isArray(cell.c) && cell.c.length > 0) {
						pushComments(encodeCell({ r: rowIndex, c: columnIndex }), cell);
					}
				}
			}
		};
		if (denseRows.length <= 65_536) {
			for (let rowIndex = 0; rowIndex < denseRows.length; ++rowIndex) {
				const row = denseRows[rowIndex];
				if (row) {
					scanDenseRow(rowIndex, row);
				}
			}
		} else {
			for (const rowKey of Object.keys(denseRows)) {
				const rowIndex = Number(rowKey);
				if (
					!Number.isInteger(rowIndex) ||
					String(rowIndex) !== rowKey ||
					rowIndex < 0 ||
					rowIndex >= XLSX_MAX_ROWS
				) {
					continue;
				}
				const row = denseRows[rowIndex];
				if (row) {
					scanDenseRow(rowIndex, row);
				}
			}
		}
	} else {
		for (const ref of Object.keys(sheet)) {
			if (ref.charCodeAt(0) === 33) {
				continue;
			}
			const cell = (sheet as any)[ref];
			if (!cell) {
				continue;
			}
			if (!SPARSE_CELL_REF_RE.test(ref)) {
				continue;
			}
			const address = decodeCell(ref);
			if (address.r >= XLSX_MAX_ROWS || address.c >= XLSX_MAX_COLUMNS) {
				continue;
			}
			budget?.charge("worksheet comment scan cell", 1);
			if (Array.isArray(cell.c) && cell.c.length > 0) {
				pushComments(ref, cell);
			}
		}
	}

	return out;
}

/** A parsed comment entry with cell reference, author, and text content */
export interface RawComment {
	ref: string;
	author: string;
	t: string;
	/** Raw rich-text XML */
	r?: string;
	/** HTML representation */
	h?: string;
	/** GUID for threaded comments */
	guid?: string;
	/** Whether this is a threaded comment (1 = threaded) */
	T?: number;
}

/**
 * Insert parsed comments into a worksheet, attaching them to the appropriate cells.
 *
 * Creates empty cells if needed and expands the sheet range to include comment cells.
 * When inserting threaded comments, any existing legacy comments on the same cell are removed.
 *
 * @param sheet - Target worksheet
 * @param comments - Array of parsed comment entries
 * @param threaded - Whether these are threaded (modern) comments
 * @param people - Optional people list for resolving threaded comment author IDs to display names
 */
export function insertCommentsIntoSheet(
	sheet: WorkSheet,
	comments: RawComment[],
	threaded: boolean,
	people?: { name: string; id: string }[],
	budget = new WorksheetCellBudget(undefined, DEFAULT_MAX_IMPORT_CELLS),
	authorNames?: ReadonlyMap<string, string>,
): void {
	const dense = (sheet as any)["!data"] != null;
	const names = authorNames ?? new Map(people?.map(({ id, name }) => [id, name] as const).reverse());
	const seen = new Map<string, boolean>();
	for (const comment of comments) {
		const r = decodeWorksheetCell(comment.ref);
		if (!r) {
			continue;
		}
		budget.charge("worksheet comment", 1);
		let cell: any;
		if (dense) {
			if (!(sheet as any)["!data"][r.r]) {
				(sheet as any)["!data"][r.r] = [];
			}
			cell = (sheet as any)["!data"][r.r][r.c];
		} else {
			cell = (sheet as any)[comment.ref];
		}

		if (!cell) {
			budget.charge("worksheet cell", 1);
			cell = { t: "z" };
			if (dense) {
				(sheet as any)["!data"][r.r][r.c] = cell;
			} else {
				(sheet as any)[comment.ref] = cell;
			}
			// Expand sheet range to include the cell with the comment
			// "BDWGO1000001:A1" is a sentinel range that decodes to a maximally inverted range
			const range = safeDecodeRange(sheet["!ref"] || "BDWGO1000001:A1");
			if (range.s.r > r.r) {
				range.s.r = r.r;
			}
			if (range.e.r < r.r) {
				range.e.r = r.r;
			}
			if (range.s.c > r.c) {
				range.s.c = r.c;
			}
			if (range.e.c < r.c) {
				range.e.c = r.c;
			}
			sheet["!ref"] = encodeRange(range);
		}

		if (!cell.c) {
			cell.c = [];
		}
		const o: any = { a: comment.author, t: comment.t, r: comment.r, T: threaded };
		if (comment.h) {
			o.h = comment.h;
		}

		// Inspect pre-existing comments only once for this cell.
		let hasThread = seen.get(comment.ref);
		if (hasThread === undefined) {
			hasThread = false;
			let retained = 0;
			for (const previous of cell.c) {
				if (previous.T) {
					hasThread = true;
				}
				if (!threaded || previous.T) {
					cell.c[retained++] = previous;
				}
			}
			cell.c.length = retained;
			seen.set(comment.ref, threaded || hasThread);
		}
		if (!threaded && hasThread) {
			continue;
		}
		if (threaded) {
			o.a = names.get(o.a) || o.a;
		}
		cell.c.push(o);
	}
}

/** Parse a simple inline string item for comment text content */
function parse_si_simple(x: string): { t: string; r: string; h: string } {
	if (!x) {
		return { t: "", r: "", h: "" };
	}
	const t = unescapeXml(elementText(x, "t") ?? "");
	return { t, r: x, h: t };
}

/**
 * Parse comments XML (ECMA-376 18.7 Comments).
 *
 * Extracts the author list and comment entries from a comments.xml part.
 *
 * @param data - Raw XML string of the comments file
 * @param opts - Parsing options (sheetRows, cellHTML)
 * @returns Array of parsed comment entries
 */
export function parseCommentsXml(data: string, opts?: any): RawComment[] {
	const authorXml = elementText(data, "authors") ?? "";
	const authors = Array.from(scanElements(authorXml, "author"), ({ contentStart, contentEnd }) =>
		unescapeXml(authorXml.slice(contentStart, contentEnd)),
	);
	const list = elementText(data, "commentList") ?? "";
	const commentList: RawComment[] = [];
	for (const item of scanElements(list, "comment")) {
		const attrs = parseXmlTag(list.slice(item.start, item.contentStart), undefined, undefined, opts);
		const cell = decodeWorksheetCell(attrs.ref);
		if (!cell || (opts?.sheetRows && opts.sheetRows <= cell.r)) {
			continue;
		}
		const body = list.slice(item.contentStart, item.contentEnd);
		const text = firstElement(body, "text");
		const rt = parse_si_simple(text ? body.slice(text.start, text.end) : "");
		const comment: RawComment = {
			author: authors[attrs.authorId] || "sheetjsghost",
			ref: attrs.ref,
			guid: attrs.guid,
			t: rt.t.replace(/\r\n?/g, "\n"),
			r: rt.r,
		};
		if (opts?.cellHTML) {
			comment.h = rt.h;
		}
		commentList.push(comment);
	}
	return commentList;
}

/**
 * Write comments XML (ECMA-376 18.7).
 *
 * Serializes comment data into the legacy comments.xml format. For threaded comments,
 * the text is flattened into "Comment:/Reply:" format for backward compatibility.
 *
 * @param data - Array of [cell_ref, comments_array] tuples
 * @returns Complete comments.xml string
 */
export function writeCommentsXml(data: [string, any[]][]): string {
	const o: string[] = [XML_HEADER, writeXmlElement("comments", null, { xmlns: XMLNS_main[0] })];

	// Build unique author list
	const authors = new Map<string, number>();
	const addAuthor = (name: string): void => {
		if (authors.has(name)) {
			return;
		}
		authors.set(name, authors.size);
		o.push("<author>" + escapeXml(name) + "</author>");
	};
	o.push("<authors>");
	for (const [, comments] of data) {
		for (const comment of comments) {
			addAuthor(String(comment.a ?? ""));
			if (comment.T && comment.ID) {
				addAuthor("tc=" + comment.ID);
			}
		}
	}
	if (!authors.size) {
		addAuthor("SheetJ5");
	}
	o.push("</authors>");
	o.push("<commentList>");

	data.forEach((d) => {
		let lastauthor = 0;
		const ts: string[] = [];
		let tcnt = 0;
		if (d[1][0] && d[1][0].T && d[1][0].ID) {
			lastauthor = authors.get("tc=" + d[1][0].ID) ?? 0;
		}
		d[1].forEach((c: any) => {
			if (c.a) {
				lastauthor = authors.get(String(c.a ?? "")) ?? 0;
			}
			if (c.T) {
				++tcnt;
			}
			ts.push(c.t == null ? "" : String(c.t));
		});
		if (tcnt === 0) {
			// Non-threaded: each comment gets its own <comment> element
			d[1].forEach((c: any) => {
				o.push(
					'<comment ref="' + escapeXml(d[0]) + '" authorId="' + authors.get(String(c.a ?? "")) + '"><text>',
				);
				o.push(writeXmlTag("t", c.t == null ? "" : escapeXml(c.t)));
				o.push("</text></comment>");
			});
		} else {
			// Threaded: merge all replies into a single <comment> with formatted text
			if (d[1][0] && d[1][0].T && d[1][0].ID) {
				lastauthor = authors.get("tc=" + d[1][0].ID) ?? 0;
			}
			o.push('<comment ref="' + escapeXml(d[0]) + '" authorId="' + lastauthor + '"><text>');
			let t = "Comment:\n    " + ts[0] + "\n";
			for (let i = 1; i < ts.length; ++i) {
				t += "Reply:\n    " + ts[i] + "\n";
			}
			o.push(writeXmlTag("t", escapeXml(t)));
			o.push("</text></comment>");
		}
	});
	o.push("</commentList>");
	if (o.length > 2) {
		o.push("</comments>");
		// Convert self-closing <comments .../> to opening tag
		o[1] = o[1].replace("/>", ">");
	}
	return o.join("");
}

/**
 * Parse threaded comments XML (MS-XLSX 2.1.17).
 *
 * Threaded comments are a modern Excel feature that supports reply chains.
 * Each comment has a personId (author), optional parentId (reply), and text.
 *
 * @param data - Raw XML string of the threadedComment file
 * @param opts - Parsing options
 * @returns Array of parsed threaded comment entries
 */
export function parseTcmntXml(data: string, _opts?: any): RawComment[] {
	const out: RawComment[] = [];
	for (const item of scanElements(data, "threadedComment")) {
		const attrs = parseXmlTag(data.slice(item.start, item.contentStart), undefined, undefined, _opts);
		const cell = decodeWorksheetCell(attrs.ref);
		if (!cell || (_opts?.sheetRows && _opts.sheetRows <= cell.r)) {
			continue;
		}
		const text = elementText(data.slice(item.contentStart, item.contentEnd), "text");
		if (text !== undefined) {
			out.push({
				author: attrs.personId,
				guid: attrs.id,
				ref: attrs.ref,
				T: 1,
				t: unescapeXml(text).replace(/\r\n?/g, "\n"),
			});
		}
	}
	return out;
}

/**
 * Write threaded comments XML (MS-XLSX 2.1.17).
 *
 * Generates GUIDs for each threaded comment using a deterministic counter.
 * The first comment in a chain is the root; subsequent comments reference it via parentId.
 *
 * @param comments - Array of [cell_ref, comments_array] tuples
 * @param people - Mutable people list (new authors are appended)
 * @param opts - Options with tcid counter for generating unique GUIDs
 * @returns Complete threadedComment XML string
 */
export function writeTcmntXml(
	comments: [string, any[]][],
	people: string[],
	opts: { tcid: number; personIds?: Map<string, number> },
): string {
	const o: string[] = [
		XML_HEADER,
		writeXmlElement("ThreadedComments", null, { xmlns: XMLNS.TCMNT }).replace(/\/>/, ">"),
	];
	const personIds = opts.personIds ?? new Map(people.map((person, index) => [person, index] as const).reverse());
	comments.forEach((carr) => {
		let rootid = "";
		(carr[1] || []).forEach((c: any, idx: number) => {
			if (!c.T) {
				delete c.ID;
				return;
			}
			if (c.a && !personIds.has(c.a)) {
				personIds.set(c.a, people.length);
				people.push(c.a);
			}
			// Generate a deterministic GUID using the tcid counter (zero-padded to 12 digits)
			const tcopts: any = {
				ref: carr[0],
				id: "{54EE7951-7262-4200-6969-" + ("000000000000" + opts.tcid++).slice(-12) + "}",
			};
			if (idx === 0) {
				rootid = tcopts.id; // First comment is the root of the thread
			} else {
				tcopts.parentId = rootid; // Replies reference the root
			}
			c.ID = tcopts.id;
			if (c.a) {
				// Person GUID uses a different prefix than comment GUID
				tcopts.personId = "{54EE7950-7262-4200-6969-" + ("000000000000" + personIds.get(c.a)).slice(-12) + "}";
			}
			o.push(
				writeXmlElement(
					"threadedComment",
					writeXmlTag("text", escapeXml(c.t == null ? "" : String(c.t))),
					tcopts,
				),
			);
		});
	});
	o.push("</ThreadedComments>");
	return o.join("");
}

/**
 * Parse people XML (MS-XLSX 2.1.18).
 *
 * The people list maps person GUIDs to display names for threaded comment authorship.
 *
 * @param data - Raw XML string of the person.xml file
 * @returns Array of person entries with name and id
 */
export function parsePeopleXml(data: string): { name: string; id: string }[] {
	const out: { name: string; id: string }[] = [];
	for (const tag of scanTags(data)) {
		if (tag.name !== "person" || tag.closing) {
			continue;
		}
		const attrs = parseXmlTag(data.slice(tag.start, tag.end));
		if (attrs.id != null) {
			out.push({ name: unescapeXml(attrs.displayname ?? ""), id: attrs.id });
		}
	}
	return out;
}

/**
 * Write people XML for threaded comments authorship.
 *
 * @param people - Array of author display names
 * @returns Complete person.xml string
 */
export function writePeopleXml(people: string[]): string {
	const o: string[] = [
		XML_HEADER,
		writeXmlElement("personList", null, {
			xmlns: XMLNS.TCMNT,
			"xmlns:x": XMLNS_main[0],
		}).replace(/\/>/, ">"),
	];
	people.forEach((person, idx) => {
		o.push(
			writeXmlElement("person", null, {
				displayName: person,
				// Deterministic GUID based on index
				id: "{54EE7950-7262-4200-6969-" + ("000000000000" + idx).slice(-12) + "}",
				userId: person,
				providerId: "None",
			}),
		);
	});
	o.push("</personList>");
	return o.join("");
}
