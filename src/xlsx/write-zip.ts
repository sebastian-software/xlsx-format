import { XlsxError } from "../errors.js";
import {
	DEFAULT_MAX_EXPORT_CELLS,
	DEFAULT_MAX_TEXT_CHARS,
	DEFAULT_MAX_WORKBOOK_CELLS,
	WorksheetCellBudget,
	XLSX_MAX_COLUMNS,
	XLSX_MAX_ROWS,
} from "../utils/worksheet-budget.js";
import type { CellObject, WorkBook, WorkSheet } from "../types.js";
import type { ZipArchive } from "../zip/index.js";
import type { Relationships } from "../opc/relationships.js";
import { zipCreate, zipAddString } from "../zip/index.js";
import { createContentTypes, writeContentTypes } from "../opc/content-types.js";
import { writeRelationships, addRelationship, getRelsPath } from "../opc/relationships.js";
import { writeCoreProperties } from "../opc/core-properties.js";
import { writeExtendedProperties } from "../opc/extended-properties.js";
import { writeCustomProperties } from "../opc/custom-properties.js";
import { writeSstXml } from "./shared-strings.js";
import { buildStyleRegistry, writeStylesXml } from "./styles.js";
import { write_theme_xml } from "./theme.js";
import { writeWorkbookXml } from "./workbook.js";
import { writeWorksheetXml } from "./worksheet.js";
import { collectCellComments, writeCommentsXml, writeTcmntXml, writePeopleXml } from "./comments.js";
import { writeVml } from "./vml.js";
import { writeMetadataXml } from "./metadata.js";
import { RELS as RELTYPE } from "../xml/namespaces.js";

/**
 * Single-pass sparse worksheet scanner used during XLSX writing:
 * simultaneously collects cell comments and buckets cells by [row][col]
 * using V8's already-internalized Object.keys strings instead of performing
 * per-cell concatenated-string hash lookups in writeWorksheetXml.
 */
function scanSparseWorksheetForWrite(
	ws: WorkSheet,
	budget: WorksheetCellBudget,
): {
	comments: [string, any[]][];
	rowBuckets: Map<number, { col: number; cell: CellObject }[]>;
} {
	const comments: [string, any[]][] = [];
	const rowBuckets = new Map<number, { col: number; cell: CellObject }[]>();
	const keys = Object.keys(ws);
	for (let i = 0; i < keys.length; ++i) {
		const ref = keys[i];
		const len = ref.length;
		if (len < 2) {
			continue;
		}
		const c0 = ref.charCodeAt(0);
		if (c0 < 65 || c0 > 90) {
			continue;
		}
		let col = c0 - 64;
		let j = 1;
		while (j < len) {
			const ch = ref.charCodeAt(j);
			if (ch >= 65 && ch <= 90) {
				col = 26 * col + (ch - 64);
				++j;
			} else {
				break;
			}
		}
		if (j > 3 || j === len) {
			continue;
		}
		const d0 = ref.charCodeAt(j);
		if (d0 < 49 || d0 > 57) {
			continue;
		}
		let row = d0 - 48;
		++j;
		let valid = true;
		while (j < len) {
			const ch = ref.charCodeAt(j);
			if (ch < 48 || ch > 57) {
				valid = false;
				break;
			}
			row = 10 * row + (ch - 48);
			++j;
		}
		if (!valid) {
			continue;
		}
		const r = row - 1;
		const c = col - 1;
		if (r >= XLSX_MAX_ROWS || c >= XLSX_MAX_COLUMNS) {
			continue;
		}
		const cell = (ws as any)[ref] as CellObject | undefined;
		if (!cell) {
			continue;
		}
		budget.charge("worksheet comment scan cell", 1);
		let rowArr = rowBuckets.get(r);
		if (!rowArr) {
			rowArr = [];
			rowBuckets.set(r, rowArr);
		}
		rowArr.push({ col: c, cell });
		const cellComments = (cell as any).c;
		if (Array.isArray(cellComments) && cellComments.length > 0) {
			budget.charge("worksheet comment", cellComments.length);
			const copied: any = cellComments.map((comment: any) => ({ ...comment }));
			if ((cellComments as any).hidden != null) {
				copied.hidden = (cellComments as any).hidden;
			}
			comments.push([ref, copied]);
		}
	}
	return { comments, rowBuckets };
}

/**
 * Write a WorkBook to a ZIP archive in XLSX format.
 *
 * Orchestrates the serialization of all workbook parts: core/extended/custom
 * properties, worksheets, shared strings, styles, theme, metadata, comments
 * (both simple and threaded), VML drawings, and relationships.
 *
 * @param wb - WorkBook to serialize
 * @param opts - Write options (mutated to carry shared state like Strings and rels)
 * @returns ZipArchive containing all XLSX parts ready for final compression
 */
export function writeZipXlsx(wb: WorkBook, opts: any): ZipArchive {
	// Initialize shared write state on opts
	opts.rels = { "!id": {} } as any; // Top-level .rels
	opts.wbrels = { "!id": {} } as any; // xl/_rels/workbook.xml.rels
	opts.Strings = [] as any; // Shared string table accumulator
	opts.Strings.Count = 0;
	opts.Strings.Unique = 0;
	opts.revStrings = new Map(); // Reverse lookup: string -> SST index

	const ct = createContentTypes();
	const zip = zipCreate();
	const outputBudget = new WorksheetCellBudget(opts.maxOutputChars, DEFAULT_MAX_TEXT_CHARS, "maxOutputChars");
	opts.outputBudget = outputBudget;
	opts.stringWorkBudget = new WorksheetCellBudget(opts.maxOutputChars, DEFAULT_MAX_TEXT_CHARS, "maxOutputChars");
	opts.workbookCellBudget = new WorksheetCellBudget(
		opts.maxWorkbookCells,
		DEFAULT_MAX_WORKBOOK_CELLS,
		"maxWorkbookCells",
	);
	if (wb.SheetNames.length > opts.workbookCellBudget.limit) {
		throw new XlsxError("LIMIT_EXCEEDED", "Workbook sheet count exceeds limit " + opts.workbookCellBudget.limit);
	}
	const addPart = (path: string, xml: string): void => {
		outputBudget.charge("XLSX output character", xml.length);
		zipAddString(zip, path, xml);
	};
	let filePath = "";

	opts.cellXfs = [];
	if (opts.cellStyles) {
		opts.styleRegistry = buildStyleRegistry(wb, opts);
	}

	if (!wb.Props) {
		wb.Props = {};
	}

	// --- Core properties (title, author, dates, etc.) ---
	filePath = "docProps/core.xml";
	addPart(filePath, writeCoreProperties(wb.Props, opts));
	ct.coreprops.push(filePath);
	addRelationship(opts.rels, 2, filePath, RELTYPE.CORE_PROPS);

	// --- Extended properties (application name, sheet names, etc.) ---
	filePath = "docProps/app.xml";
	if (wb.Props && (wb.Props as any).SheetNames) {
		/* already set */
	} else if (!wb.Workbook || !wb.Workbook.Sheets) {
		(wb.Props as any).SheetNames = wb.SheetNames;
	} else {
		// Exclude "veryHidden" sheets (Hidden === 2) from the app properties
		const visibleSheetNames: string[] = [];
		for (let sheetIdx = 0; sheetIdx < wb.SheetNames.length; ++sheetIdx) {
			if ((wb.Workbook.Sheets[sheetIdx] || ({} as any)).Hidden !== 2) {
				visibleSheetNames.push(wb.SheetNames[sheetIdx]);
			}
		}
		(wb.Props as any).SheetNames = visibleSheetNames;
	}
	(wb.Props as any).Worksheets = (wb.Props as any).SheetNames.length;
	addPart(filePath, writeExtendedProperties(wb.Props));
	ct.extprops.push(filePath);
	addRelationship(opts.rels, 3, filePath, RELTYPE.EXT_PROPS);

	// --- Custom properties ---
	if (wb.Custprops !== wb.Props && Object.keys(wb.Custprops || {}).length > 0) {
		filePath = "docProps/custom.xml";
		addPart(filePath, writeCustomProperties(wb.Custprops));
		ct.custprops.push(filePath);
		addRelationship(opts.rels, 4, filePath, RELTYPE.CUST_PROPS);
	}

	// People list for threaded comments; starts with a default author
	const people: string[] = ["SheetJ5"];
	opts.personIds = new Map([[people[0], 0]]);
	opts.tcid = 0; // Threaded comment ID counter

	const commentScanBudget = new WorksheetCellBudget(
		opts.maxWorkbookCells,
		DEFAULT_MAX_WORKBOOK_CELLS,
		"maxWorkbookCells",
	);
	// --- Worksheets ---
	for (let rId = 1; rId <= wb.SheetNames.length; ++rId) {
		const wsrels: Relationships = { "!id": {} };
		const ws = wb.Sheets[wb.SheetNames[rId - 1]];
		let comments: [string, any[]][] = [];
		let sparseRowBuckets: Map<number, { col: number; cell: CellObject }[]> | undefined;
		let needtc = false;

		if (ws) {
			const budget = new WorksheetCellBudget(
				opts.maxWorksheetCells,
				DEFAULT_MAX_EXPORT_CELLS,
				"maxWorksheetCells",
				commentScanBudget,
			);
			if ((ws as any)["!data"] != null) {
				comments = collectCellComments(ws, budget);
			} else {
				const scanned = scanSparseWorksheetForWrite(ws, budget);
				comments = scanned.comments;
				sparseRowBuckets = scanned.rowBuckets;
			}
			// Preserve the historical internal staging property as a fallback.
			if (comments.length === 0 && Array.isArray((ws as any)["!comments"])) {
				budget.charge("worksheet comment group", (ws as any)["!comments"].length);
				comments = (ws as any)["!comments"].map(([ref, list]: [string, any[]]) => {
					budget.charge("worksheet comment", list.length);
					const copied = list.map((comment) => ({ ...comment }));
					if ((list as any).hidden != null) {
						(copied as any).hidden = (list as any).hidden;
					}
					return [ref, copied];
				});
			}
			for (const [, list] of comments) {
				for (const comment of list) {
					opts.stringWorkBudget.charge(
						"XLSX comment character",
						String(comment.a ?? "").length + String(comment.t ?? "").length,
					);
				}
			}
			// A public helper can append a legacy-shaped comment to an imported thread.
			// Serialize the copied list as one thread so no comment is discarded.
			for (const [, list] of comments) {
				if (list.some((comment) => comment.T === true)) {
					for (const comment of list) {
						comment.T = true;
					}
				}
			}
			needtc = comments.some(([, list]) => list.some((comment) => comment.T === true));
			if (needtc) {
				addRelationship(wsrels, -1, "../threadedComments/threadedComment" + rId + ".xml", RELTYPE.TCMNT);
			}
			if (comments.length > 0) {
				addRelationship(wsrels, -1, "../comments" + rId + ".xml", RELTYPE.CMNT);
				addRelationship(wsrels, -1, "../drawings/vmlDrawing" + rId + ".vml", RELTYPE.VML);
			}
		}

		filePath = "xl/worksheets/sheet" + rId + ".xml";
		zipAddString(zip, filePath, writeWorksheetXml(ws || ({} as any), opts, rId - 1, wsrels, wb, sparseRowBuckets));
		ct.sheets.push(filePath);
		addRelationship(opts.wbrels, -1, "worksheets/sheet" + rId + ".xml", RELTYPE.SHEET);

		if (comments.length > 0) {
			// Write threaded comments if needed
			if (needtc) {
				const cf = "xl/threadedComments/threadedComment" + rId + ".xml";
				addPart(cf, writeTcmntXml(comments, people, opts));
				ct.threadedcomments.push(cf);
			}

			// Write legacy comments XML (always needed when comments exist)
			const cf2 = "xl/comments" + rId + ".xml";
			addPart(cf2, writeCommentsXml(comments));
			ct.comments.push(cf2);

			// Write VML drawing for comment anchor shapes and visibility.
			addPart("xl/drawings/vmlDrawing" + rId + ".vml", writeVml(rId, comments));
		}

		// Write per-sheet relationships if any exist
		if ((wsrels["!id"] as any).rId1) {
			addPart(getRelsPath(filePath), writeRelationships(wsrels));
		}
	}

	// --- Shared strings ---
	if (opts.Strings != null && opts.Strings.length > 0) {
		filePath = "xl/sharedStrings.xml";
		zipAddString(zip, filePath, writeSstXml(opts.Strings, opts));
		ct.strs.push(filePath);
		addRelationship(opts.wbrels, -1, "sharedStrings.xml", RELTYPE.SST);
	}

	// --- Workbook ---
	filePath = "xl/workbook.xml";
	addPart(filePath, writeWorkbookXml(wb));
	ct.workbooks.push(filePath);
	addRelationship(opts.rels, 1, filePath, RELTYPE.WB);

	// --- Theme ---
	filePath = "xl/theme/theme1.xml";
	addPart(filePath, write_theme_xml());
	ct.themes.push(filePath);
	addRelationship(opts.wbrels, -1, "theme/theme1.xml", RELTYPE.THEME);

	// --- Styles ---
	filePath = "xl/styles.xml";
	addPart(filePath, writeStylesXml(wb, opts));
	ct.styles.push(filePath);
	addRelationship(opts.wbrels, -1, "styles.xml", RELTYPE.STY);

	// --- Metadata (dynamic array support) ---
	filePath = "xl/metadata.xml";
	addPart(filePath, writeMetadataXml());
	ct.metadata.push(filePath);
	addRelationship(opts.wbrels, -1, "metadata.xml", RELTYPE.META);

	// --- People (for threaded comments authorship) ---
	if (people.length > 1) {
		filePath = "xl/persons/person.xml";
		addPart(filePath, writePeopleXml(people));
		ct.people.push(filePath);
		addRelationship(opts.wbrels, -1, "persons/person.xml", RELTYPE.PEOPLE);
	}

	// --- Content types and top-level relationships ---
	addPart("[Content_Types].xml", writeContentTypes(ct, opts));
	addPart("_rels/.rels", writeRelationships(opts.rels));
	addPart("xl/_rels/workbook.xml.rels", writeRelationships(opts.wbrels));

	return zip;
}
