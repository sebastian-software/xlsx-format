import {
	DEFAULT_MAX_IMPORT_CELLS,
	DEFAULT_MAX_TEXT_CHARS,
	DEFAULT_MAX_WORKBOOK_CELLS,
	WorksheetCellBudget,
} from "../utils/worksheet-budget.js";
import type { WorkBook, WorkSheet, ReadOptions } from "../types.js";
import type { ZipArchive } from "../zip/index.js";
import type { ContentTypes } from "../opc/content-types.js";
import type { Relationships } from "../opc/relationships.js";
import type { SST } from "./shared-strings.js";
import type { StylesData } from "./styles.js";
import type { ThemeData } from "./theme.js";
import type { WorkbookFile, SheetEntry } from "./workbook.js";
import { XlsxError } from "../errors.js";
import { resolveZipPath, zipReadString, zipHas } from "../zip/index.js";
import { parseContentTypes } from "../opc/content-types.js";
import { getRelsPath, parseRelationships } from "../opc/relationships.js";
import { parseCoreProperties } from "../opc/core-properties.js";
import { parseExtendedProperties } from "../opc/extended-properties.js";
import { parseCustomProperties } from "../opc/custom-properties.js";
import { parseSstXml } from "./shared-strings.js";
import { parseStylesXml } from "./styles.js";
import { parse_theme_xml } from "./theme.js";
import { parseWorkbookXml } from "./workbook.js";
import { parseWorksheetXml, resolveSharedStrings } from "./worksheet.js";
import { parseCommentsXml, parseTcmntXml, parsePeopleXml, insertCommentsIntoSheet } from "./comments.js";
import { parseVml } from "./vml.js";
import { parseMetadataXml } from "./metadata.js";
import { parseCalcChainXml } from "./calc-chain.js";
import { RELS as RELTYPE } from "../xml/namespaces.js";
import { unescapeXml } from "../xml/escape.js";
import { assertXmlPartLimits } from "../xml/limits.js";

/** Strip a leading "/" from a path (ZIP entries don't use leading slashes) */
function stripLeadingSlash(x: string): string {
	return x.charAt(0) === "/" ? x.slice(1) : x;
}

/**
 * Resolve a relative path against a base path.
 * Handles ".." segments for paths like "../comments1.xml" relative to "xl/worksheets/sheet1.xml".
 */
function resolve_path(target: string, basePath: string): string {
	if (target.charAt(0) === "/") {
		return target;
	}
	const base = basePath.slice(0, basePath.lastIndexOf("/") + 1);
	const parts = (base + target).split("/");
	const resolved: string[] = [];
	for (const p of parts) {
		if (p === "..") {
			resolved.pop();
		} else if (p !== ".") {
			resolved.push(p);
		}
	}
	return resolved.join("/");
}

/**
 * Read a file from the ZIP as a string.
 * Throws if the file is not found and safe is not set.
 */
function getZipString(
	zip: ZipArchive,
	path: string,
	safe?: boolean,
	opts?: ReadOptions & { xmlReadBudget?: WorksheetCellBudget },
): string | null {
	const entry = resolveZipPath(zip, path);
	if (entry !== null) {
		opts?.xmlReadBudget?.charge("workbook XML byte", zip.files[entry].byteLength);
	}
	const p = entry === null ? null : zipReadString(zip, entry);
	if (p == null && !safe) {
		throw new XlsxError("NOT_FOUND", "Could not find " + path);
	}
	if (p != null) {
		assertXmlPartLimits(path, p, opts);
	}
	return p;
}

/** Read ZIP entry data as string (alias for XML-based files) */
function getZipData(
	zip: ZipArchive,
	path: string,
	safe?: boolean,
	opts?: ReadOptions & { xmlReadBudget?: WorksheetCellBudget },
): string | null {
	return getZipString(zip, path, safe, opts);
}

/** Recognized relationship types for worksheets (standard and transitional) */
const RELS_WS = [
	"http://schemas.openxmlformats.org/officeDocument/2006/relationships/worksheet",
	"http://purl.oclc.org/ooxml/officeDocument/relationships/worksheet",
];

/** Determine the sheet type from a relationship type URI */
function get_sheet_type(n: string): string {
	if (RELS_WS.indexOf(n) > -1) {
		return "sheet";
	}
	return n && n.length ? n : "sheet";
}

/**
 * Safely map workbook sheet entries to their target paths and types using
 * the workbook relationships. Returns null if mapping fails.
 */
function safe_parse_wbrels(wbrels: Relationships, sheets: SheetEntry[]): [string, string, string][] | null {
	if (!wbrels) {
		return null;
	}
	try {
		const result: [string, string, string][] = sheets.map((sheetEntry) => {
			const id = (sheetEntry as any).id || (sheetEntry as any).strRelID;
			// [name, target path, sheet type]
			return [sheetEntry.name, wbrels["!id"][id].Target, get_sheet_type(wbrels["!id"][id].Type)];
		});
		return result.length === 0 ? null : result;
	} catch {
		return null;
	}
}

/**
 * Optional worksheet relationships and annotations are best-effort in normal
 * mode. Caller configuration failures must still surface, since retrying after
 * silently ignoring a configured limit would bypass the caller's policy.
 */
function tolerateOptionalSheetError(error: unknown, opts: ReadOptions): void {
	if (
		opts.WTF ||
		(error instanceof XlsxError && (error.code === "LIMIT_EXCEEDED" || error.code === "INVALID_ARGUMENT"))
	) {
		throw error;
	}
}

/**
 * Parse a required worksheet and then best-effort optional relationships,
 * comments, threaded comments, and VML drawings.
 */
function parse_sheet(
	zip: ZipArchive,
	path: string,
	relsPath: string,
	sheetName: string,
	idx: number,
	sheetRels: Record<string, Relationships>,
	sheets: Record<string, WorkSheet>,
	opts: any,
	wb: WorkbookFile,
	themes: ThemeData,
	styles: StylesData,
	strs: SST,
): void {
	let relationships: Relationships;
	try {
		relationships = parseRelationships(getZipString(zip, relsPath, true, opts), path, opts);
	} catch (error) {
		tolerateOptionalSheetError(error, opts);
		relationships = parseRelationships(null, path, opts);
	}
	sheetRels[sheetName] = relationships;

	const data = getZipData(zip, path, false, opts)!;

	const budget = new WorksheetCellBudget(
		opts.maxWorksheetCells,
		DEFAULT_MAX_IMPORT_CELLS,
		"maxWorksheetCells",
		opts.workbookCellBudget,
	);
	const sheetOptions = { ...opts, sheetCellBudget: budget };
	const _ws = parseWorksheetXml(data, sheetOptions, idx, relationships, wb, themes, styles);

	// Replace SST index placeholders with actual string values
	resolveSharedStrings(_ws, strs, opts);

	sheets[sheetName] = _ws;

	try {
		// Scan sheet relationships for comments and threaded comments
		const comments: any[] = [];
		const commentCells = new Set<string>();
		const legacyComments: Parameters<typeof insertCommentsIntoSheet>[1] = [];
		const tcomments: Parameters<typeof insertCommentsIntoSheet>[1] = [];
		const seenParts = new Set<string>();

		for (const rel of Object.values(relationships["!id"])) {
			if (rel.Type !== RELTYPE.CMNT && rel.Type !== RELTYPE.TCMNT) {
				continue;
			}
			const entry = resolveZipPath(zip, resolve_path(rel.Target, path));
			if (entry === null || seenParts.has(entry)) {
				continue;
			}
			seenParts.add(entry);
			const data = getZipData(zip, entry, true, opts);
			if (!data) {
				continue;
			}
			const threaded = rel.Type === RELTYPE.TCMNT;
			const parsed = threaded ? parseTcmntXml(data, opts) : parseCommentsXml(data, opts);
			for (const comment of parsed) {
				opts.textBudget?.charge("workbook comment text", (comment.t?.length ?? 0) + (comment.r?.length ?? 0));
				if (threaded) {
					tcomments.push(comment);
				} else {
					legacyComments.push(comment);
					if (!commentCells.has(comment.ref)) {
						commentCells.add(comment.ref);
						comments.push(comment);
					}
				}
			}
		}
		insertCommentsIntoSheet(_ws, legacyComments, false, undefined, budget);
		insertCommentsIntoSheet(_ws, tcomments, true, undefined, budget, opts.authorNames);

		// Parse legacy VML drawings (comment anchor shapes)
		const legacyDrawing = relationships?.["!id"]?.[(_ws as any)["!legrel"]];
		if (legacyDrawing) {
			const dfile = resolve_path(legacyDrawing.Target, path);
			const draw = getZipString(zip, dfile, true, opts);
			if (draw) {
				parseVml(draw, _ws, comments);
			}
		}
	} catch (error) {
		tolerateOptionalSheetError(error, opts);
	}
}

/**
 * Parse an XLSX ZIP archive into a WorkBook object.
 *
 * Orchestrates reading of all XLSX parts: content types, relationships,
 * shared strings, themes, styles, workbook, properties, metadata, people,
 * and individual worksheets with their comments and VML drawings.
 *
 * @param zip - ZipArchive containing the XLSX file parts
 * @param opts - Read options controlling parsing behavior
 * @returns Parsed WorkBook with sheets, properties, and metadata
 * @throws XlsxError if the ZIP is not a valid XLSX file or the workbook is missing
 */
export function parseZip(zip: ZipArchive, opts?: ReadOptions): WorkBook {
	const options = {
		...opts,
		workbookCellBudget: new WorksheetCellBudget(
			opts?.maxWorkbookCells,
			DEFAULT_MAX_WORKBOOK_CELLS,
			"maxWorkbookCells",
		),
		textBudget: new WorksheetCellBudget(opts?.maxWorkbookTextChars, DEFAULT_MAX_TEXT_CHARS, "maxWorkbookTextChars"),
		xmlReadBudget: new WorksheetCellBudget(
			opts?.maxTotalUncompressedBytes,
			1024 * 1024 * 1024,
			"maxTotalUncompressedBytes",
		),
		xlmeta: undefined as ReturnType<typeof parseMetadataXml> | undefined,
		authorNames: undefined as Map<string, string> | undefined,
	};

	if (!zipHas(zip, "[Content_Types].xml")) {
		throw new XlsxError("UNSUPPORTED", "Unsupported ZIP file");
	}

	const dir: ContentTypes = parseContentTypes(getZipString(zip, "[Content_Types].xml", false, options), options);

	// Fallback: if no workbook found in content types, try the default path
	if (dir.workbooks.length === 0) {
		const binname = "xl/workbook.xml";
		if (zipHas(zip, binname)) {
			dir.workbooks.push(binname);
		}
	}
	if (dir.workbooks.length === 0) {
		throw new XlsxError("NOT_FOUND", "Could not find workbook");
	}

	const workbookPath = stripLeadingSlash(dir.workbooks[0]);
	const readWorkbookRelationships = () => {
		const expectedPath = getRelsPath(workbookPath);
		const path = zipHas(zip, expectedPath) ? expectedPath : "xl/_rels/workbook.xml.rels";
		const rels = parseRelationships(getZipString(zip, path, true, options), workbookPath, options);
		return { path, rels };
	};
	const checkedRelationships = options.rejectVba ? readWorkbookRelationships() : undefined;
	if (checkedRelationships) {
		const declaredProject = dir.vba.some((path) => typeof path === "string" && zipHas(zip, unescapeXml(path)));
		const linkedProject = Object.values(checkedRelationships.rels["!id"]).some(
			(rel) =>
				rel.Type === RELTYPE.VBA &&
				rel.TargetMode !== "External" &&
				zipHas(zip, resolve_path(rel.Target, workbookPath)),
		);
		if (declaredProject || linkedProject) {
			throw new XlsxError(
				"UNSUPPORTED",
				"Workbooks containing a VBA project cannot be read with rejectVba enabled",
			);
		}
	}

	const themes: ThemeData = { themeElements: { clrScheme: [] } };
	let styles: StylesData = { NumberFmt: {}, CellXf: [], Fonts: [], Fills: [], Borders: [] };
	let strs: SST = [];

	// Parse shared resources unless only sheet names or properties are requested
	if (!options.bookSheets && !options.bookProps) {
		// Shared String Table
		if (dir.sst) {
			const sstData = getZipData(zip, stripLeadingSlash(dir.sst), false, options)!;
			strs = parseSstXml(sstData, options);
		}

		// Theme (color scheme for styled cells)
		if (dir.themes.length) {
			const themeData = getZipString(zip, dir.themes[0].replace(/^\//, ""), true, options);
			if (themeData) {
				const parsed = parse_theme_xml(themeData);
				Object.assign(themes, parsed);
			}
		}

		// Styles (number formats, cell xf entries)
		if (dir.style) {
			const styData = getZipData(zip, stripLeadingSlash(dir.style), false, options);
			if (styData) {
				styles = parseStylesXml(styData, themes, options);
			}
		}
	}

	// Parse the workbook XML (sheet list, defined names, properties)
	const wb: WorkbookFile = parseWorkbookXml(getZipData(zip, workbookPath, false, options)!, options);

	// Parse document properties
	const props: any = {};
	if (dir.coreprops.length) {
		const propdata = getZipData(zip, stripLeadingSlash(dir.coreprops[0]), true, options);
		if (propdata) {
			Object.assign(props, parseCoreProperties(propdata));
		}
		if (dir.extprops.length) {
			const extdata = getZipData(zip, stripLeadingSlash(dir.extprops[0]), true, options);
			if (extdata) {
				parseExtendedProperties(extdata, props);
			}
		}
	}

	// Parse custom properties
	let custprops: Record<string, any> = {};
	if (!options.bookSheets || options.bookProps) {
		if (dir.custprops.length) {
			const custdata = getZipString(zip, stripLeadingSlash(dir.custprops[0]), true, options);
			if (custdata) {
				custprops = parseCustomProperties(custdata, options);
			}
		}
	}

	// Early return for bookSheets/bookProps-only mode
	const out: any = {};
	if (options.bookSheets || options.bookProps) {
		let sheets: string[] | undefined;
		if (wb.Sheets) {
			sheets = wb.Sheets.map((x: SheetEntry) => x.name);
		} else if (props.Worksheets && props.SheetNames?.length > 0) {
			sheets = props.SheetNames;
		}
		if (options.bookProps) {
			out.Props = props;
			out.Custprops = custprops;
		}
		if (options.bookSheets && sheets) {
			out.SheetNames = sheets;
		}
		if (options.bookSheets ? out.SheetNames : options.bookProps) {
			return out as WorkBook;
		}
	}

	const sheets: Record<string, WorkSheet> = Object.create(null);

	// Calculation chain (dependency order for formula recalc)
	if (options.bookDeps && dir.calcchain) {
		parseCalcChainXml(getZipData(zip, stripLeadingSlash(dir.calcchain), true, options) || "");
	}

	// Build the sheet name list from the workbook
	const sheetRels: Record<string, Relationships> = Object.create(null);
	const wbsheets = wb.Sheets;
	props.Worksheets = wbsheets.length;
	props.SheetNames = [];
	for (let j = 0; j < wbsheets.length; ++j) {
		props.SheetNames[j] = wbsheets[j].name;
	}

	const { path: wbrelsfile, rels: wbrels } = checkedRelationships ?? readWorkbookRelationships();

	// Parse cell metadata (for dynamic arrays, rich data, etc.)
	if ((dir.metadata || []).length >= 1) {
		options.xlmeta = parseMetadataXml(
			getZipData(zip, stripLeadingSlash(dir.metadata[0]), true, options) || "",
			options,
		);
	}

	// Parse people list (for threaded comment author resolution)
	if ((dir.people || []).length >= 1) {
		const people = parsePeopleXml(getZipData(zip, stripLeadingSlash(dir.people[0]), true, options) || "");
		options.authorNames = new Map();
		for (const { id, name } of people) {
			if (!options.authorNames.has(id)) {
				options.authorNames.set(id, name);
			}
		}
	}

	// Map sheet entries to their ZIP paths via workbook relationships
	const wbrelsArr = wbrels ? safe_parse_wbrels(wbrels, wb.Sheets) : null;

	// Detect legacy naming: some files use "sheet.xml" instead of "sheet1.xml"
	const nmode = zipHas(zip, "xl/worksheets/sheet.xml") ? 1 : 0;
	const requestedSheets =
		options.sheets == null
			? undefined
			: new Set(
					[options.sheets].flat().map((sheet) => (typeof sheet === "string" ? sheet.toLowerCase() : sheet)),
				);
	const parsedSheets = new Set<string>();
	if (wb.Sheets.length > options.workbookCellBudget.limit) {
		throw new XlsxError("LIMIT_EXCEEDED", "Workbook sheet count exceeds limit " + options.workbookCellBudget.limit);
	}

	for (let i = 0; i < props.Worksheets; ++i) {
		if (requestedSheets && !requestedSheets.has(i) && !requestedSheets.has(props.SheetNames[i].toLowerCase())) {
			continue;
		}
		const relation = wbrelsArr?.[i];
		if (relation && relation[2] !== "sheet") {
			continue;
		}
		let path: string;
		if (relation) {
			const target = relation[1];
			path =
				resolveZipPath(zip, "xl/" + target.replace(/[/]?xl\//, "")) ??
				resolveZipPath(zip, target) ??
				wbrelsfile.replace(/_rels\/[\S\s]*$/, "") + target;
		} else {
			path = ("xl/worksheets/sheet" + (i + 1 - nmode) + ".xml").replace(/sheet0\./, "sheet.");
		}
		const part = resolveZipPath(zip, path);
		if (part === null) {
			throw new XlsxError("NOT_FOUND", "Could not find " + path);
		}
		if (parsedSheets.has(part)) {
			throw new XlsxError("DUPLICATE", "Duplicate worksheet part " + part);
		}
		parsedSheets.add(part);

		// Derive the per-sheet .rels path from the sheet path
		const relsPath = path.replace(/^(.*)(\/)([^/]*)$/, "$1/_rels/$3.rels");
		parse_sheet(zip, path, relsPath, props.SheetNames[i], i, sheetRels, sheets, options, wb, themes, styles, strs);
	}

	const result: WorkBook = {
		Sheets: sheets,
		SheetNames: props.SheetNames,
		Props: props,
		Custprops: custprops,
		bookType: "xlsx",
	};

	// Attach workbook-level metadata (properties, sheet visibility, defined names)
	if (wb.WBProps) {
		result.Workbook = {
			WBProps: wb.WBProps,
			Sheets: wb.Sheets as any,
			Names: wb.Names as any,
		};
	}

	return result;
}
