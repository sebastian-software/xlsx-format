import { useEffect } from "react";
import { ArdoLink as Link } from "ardo/runtime";
import {
	ArdoBadge,
	ArdoCopyButton,
	ArdoPackageManagers,
	ArdoTab,
	ArdoTabList,
	ArdoTabPanel,
	ArdoTabPanels,
	ArdoTabs,
} from "ardo/ui";
import { ArrowRight, ArrowUpRight, Check, Download, Gauge, Globe, Minus, Server, ShieldCheck, Zap } from "lucide-react";
import config from "virtual:ardo/config";

export function meta() {
	const version = config.project?.version ?? "2.4.6";
	return [
		{ title: "xlsx-format — Fast, Zero-Dependency XLSX for TypeScript" },
		{
			name: "description",
			content: `Modern async XLSX reader and writer for TypeScript, Node 22+, browsers, and edge runtimes. Zero dependencies, styled reports, up to 2.2x faster than SheetJS and 4.8x faster than ExcelJS (v${version}).`,
		},
	];
}

/* ------------------------------------------------------------------ */
/*  Content model — every metric grounded in verified measurements     */
/* ------------------------------------------------------------------ */

const proofItems = [
	{ value: "0", label: "runtime dependencies", cell: "A1" },
	{ value: "2.2×", label: "faster write vs. SheetJS", cell: "B1" },
	{ value: "4.8×", label: "faster styled reports vs. ExcelJS", cell: "C1" },
	{ value: "101 kB", label: "gzipped · ESM + CJS", cell: "D1" },
];

type CodeToken = { t: string; c?: "kw" | "str" | "fn" | "op" | "cmt" };

const styledCodeLines: CodeToken[][] = [
	[{ t: "import", c: "kw" }, { t: " { arrayToSheet, createWorkbook," }],
	[{ t: "         styleRange, write } " }, { t: "from ", c: "kw" }, { t: '"xlsx-format"', c: "str" }],
	[],
	[{ t: "const", c: "kw" }, { t: " sheet " }, { t: "=", c: "op" }, { t: " arrayToSheet", c: "fn" }, { t: "(reportRows)" }],
	[{ t: "styleRange", c: "fn" }, { t: "(sheet, " }, { t: '"A2:D2"', c: "str" }, { t: ", headerStyle)" }],
	[],
	[{ t: "const", c: "kw" }, { t: " bytes " }, { t: "=", c: "op" }, { t: " await ", c: "kw" }, { t: "write", c: "fn" }, { t: "(createWorkbook(sheet), {" }],
	[{ t: "  compression: " }, { t: "true", c: "kw" }, { t: ", cellStyles: " }, { t: "true", c: "kw" }, { t: " })" }],
];

const styledCodeRaw = `import { arrayToSheet, createWorkbook, styleRange, write } from "xlsx-format";

const sheet = arrayToSheet(reportRows);
styleRange(sheet, "A2:D2", headerStyle);

const bytes = await write(createWorkbook(sheet), {
  compression: true,
  cellStyles: true,
});`;

const denseCodeLines: CodeToken[][] = [
	[{ t: "import", c: "kw" }, { t: " { read, sheetToJson } " }, { t: "from ", c: "kw" }, { t: '"xlsx-format"', c: "str" }],
	[],
	[{ t: "// Array-backed dense sheets skip V8 dictionary overhead", c: "cmt" }],
	[{ t: "const", c: "kw" }, { t: " wb " }, { t: "=", c: "op" }, { t: " await ", c: "kw" }, { t: "read", c: "fn" }, { t: "(xlsxBytes, { dense: " }, { t: "true", c: "kw" }, { t: " })" }],
	[{ t: "const", c: "kw" }, { t: " rows " }, { t: "=", c: "op" }, { t: " sheetToJson", c: "fn" }, { t: "(wb.Sheets[wb.SheetNames[0]])" }],
	[],
	[{ t: "// 20,000 × 10 cells (988 KB) parsed & converted in 152 ms", c: "cmt" }],
];

const denseCodeRaw = `import { read, sheetToJson } from "xlsx-format";

// Array-backed dense sheets skip V8 dictionary overhead
const wb = await read(xlsxBytes, { dense: true });
const rows = sheetToJson(wb.Sheets[wb.SheetNames[0]]);`;

const csvCodeLines: CodeToken[][] = [
	[{ t: "import", c: "kw" }, { t: " { jsonToSheet, sheetToCsv } " }, { t: "from ", c: "kw" }, { t: '"xlsx-format"', c: "str" }],
	[],
	[{ t: "const", c: "kw" }, { t: " sheet " }, { t: "=", c: "op" }, { t: " jsonToSheet", c: "fn" }, { t: "(userSubmittedRows)" }],
	[{ t: "// Formula-like cells (=, +, -, @) escaped by default", c: "cmt" }],
	[{ t: "const", c: "kw" }, { t: " csv " }, { t: "=", c: "op" }, { t: " sheetToCsv", c: "fn" }, { t: "(sheet)" }],
];

const csvCodeRaw = `import { jsonToSheet, sheetToCsv } from "xlsx-format";

const sheet = jsonToSheet(userSubmittedRows);
// Formula-like cells (=, +, -, @) escaped by default
const csv = sheetToCsv(sheet);`;

const sheetRows = [
	{ cells: ["Apr 2026", "12,400", "12,050", "-18,350"], negative: [3] },
	{ cells: ["May 2026", "13,100", "13,980", "44,200"], selected: true },
	{ cells: ["Jun 2026", "14,200", "14,460", "13,520"] },
];

interface BenchmarkEntry {
	name: string;
	detail: string;
	ms: number;
	extra?: string;
	tier: "primary" | "secondary" | "rival";
}

interface BenchmarkSuite {
	id: string;
	label: string;
	title: string;
	workload: string;
	headline: string;
	entries: BenchmarkEntry[];
}

const benchmarkSuites: BenchmarkSuite[] = [
	{
		id: "write",
		label: "Write · 200k cells",
		title: "JSON to compressed XLSX buffer",
		workload: "20,000 rows × 10 cols (strings, numbers, dates) · DEFLATE + SST",
		headline: "2.2× faster than SheetJS · 4.0× faster than ExcelJS",
		entries: [
			{
				name: "xlsx-format",
				detail: "dense · SST · compressed",
				ms: 171.7,
				extra: "988 KB",
				tier: "primary",
			},
			{
				name: "xlsx-format",
				detail: "sparse · SST · compressed",
				ms: 265.0,
				extra: "988 KB",
				tier: "secondary",
			},
			{
				name: "write-excel-file 4.1.7",
				detail: "columns · toBuffer",
				ms: 356.4,
				extra: "1,325 KB",
				tier: "rival",
			},
			{
				name: "xlsx / SheetJS 0.18.5",
				detail: "dense · SST · compressed",
				ms: 382.2,
				extra: "2,677 KB",
				tier: "rival",
			},
			{
				name: "ExcelJS 4.4.0",
				detail: "addRows + writeBuffer",
				ms: 692.1,
				extra: "1,025 KB",
				tier: "rival",
			},
		],
	},
	{
		id: "styled-write",
		label: "Styled write · 50k",
		title: "Styled report to compressed XLSX buffer",
		workload: "5,000 rows × 10 cols · header fills, zebra rows, borders, currency numFmt",
		headline: "2.8× faster than write-excel-file · 4.8× faster than ExcelJS",
		entries: [
			{
				name: "xlsx-format",
				detail: "dense · cellStyles · SST",
				ms: 64.7,
				extra: "269 KB",
				tier: "primary",
			},
			{
				name: "xlsx-format",
				detail: "sparse · cellStyles · SST",
				ms: 97.1,
				extra: "269 KB",
				tier: "secondary",
			},
			{
				name: "write-excel-file 4.1.7",
				detail: "styled rows · toBuffer",
				ms: 179.7,
				tier: "rival",
			},
			{
				name: "ExcelJS 4.4.0",
				detail: "styled cells + writeBuffer",
				ms: 309.5,
				tier: "rival",
			},
		],
	},
	{
		id: "read",
		label: "Read · 200k cells",
		title: "Compressed XLSX buffer to JS rows / objects",
		workload: "Same 988 KB file · 20,000 rows × 10 cols · full read + row conversion",
		headline: "1.9× faster than SheetJS · 2.3× faster than ExcelJS",
		entries: [
			{
				name: "xlsx-format",
				detail: "dense + sheetToJson",
				ms: 151.7,
				extra: "parse: 148 ms",
				tier: "primary",
			},
			{
				name: "read-excel-file 9.3.24",
				detail: "buffer → 2D rows",
				ms: 179.3,
				tier: "rival",
			},
			{
				name: "xlsx / SheetJS 0.18.5",
				detail: "dense + sheet_to_json",
				ms: 282.6,
				extra: "parse: 275 ms",
				tier: "rival",
			},
			{
				name: "xlsx-format",
				detail: "sparse + sheetToJson",
				ms: 296.4,
				extra: "parse: 220 ms",
				tier: "secondary",
			},
			{
				name: "ExcelJS 4.4.0",
				detail: "load + eachRow",
				ms: 352.8,
				tier: "rival",
			},
			{
				name: "xlsx / SheetJS 0.18.5",
				detail: "sparse + sheet_to_json",
				ms: 420.9,
				extra: "parse: 357 ms",
				tier: "rival",
			},
		],
	},
	{
		id: "styled-read",
		label: "Styled read · 50k",
		title: "Styled XLSX with cellStyles and cellDates",
		workload: "269 KB styled report · 5,000 rows × 10 cols · fonts, fills, borders, dates",
		headline: "1.55× faster than SheetJS · 1.85× faster than ExcelJS",
		entries: [
			{
				name: "xlsx-format",
				detail: "dense · cellStyles + cellDates",
				ms: 58.6,
				tier: "primary",
			},
			{
				name: "xlsx-format",
				detail: "sparse · cellStyles + cellDates",
				ms: 79.6,
				tier: "secondary",
			},
			{
				name: "xlsx / SheetJS 0.18.5",
				detail: "dense · cellStyles + cellDates",
				ms: 91.0,
				tier: "rival",
			},
			{
				name: "ExcelJS 4.4.0",
				detail: "xlsx.load(buffer)",
				ms: 108.5,
				tier: "rival",
			},
		],
	},
];

const comparisonColumns = ["xlsx-format", "SheetJS 0.18", "ExcelJS 4.4"];

const comparisonRows = [
	{
		label: "Runtime dependencies",
		values: ["0 dependencies", "7 packages", "18+ transitive packages"],
		win: 0,
	},
	{
		label: "200k-cell write (dense)",
		values: ["172 ms · 988 KB", "382 ms · 2,677 KB", "692 ms · 1,025 KB"],
		win: 0,
	},
	{
		label: "200k-cell read → JSON",
		values: ["152 ms (dense)", "283 ms (dense)", "353 ms"],
		win: 0,
	},
	{
		label: "Read / write API",
		values: ["Async Promises · named ESM", "Synchronous namespace", "Async workbook classes"],
		win: 0,
	},
	{
		label: "Styled report exports",
		values: ["Typed cell.s + helpers (65 ms)", "Pro / community forks", "Full class API (310 ms)"],
		win: 0,
	},
	{
		label: "Browser & edge bundle",
		values: ["Same ESM · 101 kB gzip", "Separate browser bundle", "exceljs.browser.js"],
		win: 0,
	},
];

const useCases = [
	{
		id: "R01",
		title: "Styled browser reports at a fraction of ExcelJS's weight and latency",
		body: "Ship branded downloads with fonts, fills, borders, number formats, merged titles, column widths, row heights, totals, and frozen panes — 4.8× faster than ExcelJS on 50k styled cells.",
		link: "/guide/styled-workbooks",
		linkText: "Styled workbooks",
	},
	{
		id: "R02",
		title: "Migrate SheetJS code without rewriting your data model",
		body: "Cell objects keep the familiar shape. Add await, switch to named imports, move from sheet_to_json to sheetToJson, and turn on dense: true for 2× faster bulk sheets.",
		link: "/guide/migration",
		linkText: "Migration guide",
	},
	{
		id: "R03",
		title: "Defend upload and export paths by default",
		body: "Built-in ZIP and XML safety limits guard against zip bombs and malformed ranges. CSV formula-like values are escaped and HTML link targets are sanitized unless you opt out.",
		link: "/guide/security",
		linkText: "Security guidance",
	},
	{
		id: "R04",
		title: "Convert spreadsheet data across JSON, arrays, CSV, TSV, and HTML",
		body: "Move cleanly between worksheets and everyday app formats with strict TypeScript types, date-system handling, and full SSF number formatting.",
		link: "/guide/getting-started",
		linkText: "Getting started",
	},
];

const runtimes = [
	{
		tag: "Browser",
		icon: Globe,
		title: "Ships straight to the client",
		body: "Works with File inputs, fetch responses, and Blob downloads using native Web CompressionStream. No separate browser bundle or polyfills.",
	},
	{
		tag: "Node 22+",
		icon: Server,
		title: "Pairs with your own I/O",
		body: "Pure in-memory Uint8Array and Buffer APIs wrap node:fs/promises, S3 streams, or HTTP responses without locking you into file paths.",
	},
	{
		tag: "Edge",
		icon: Zap,
		title: "Runs on Workers and Deno",
		body: "Zero node:fs imports and zero transitive dependencies mean Cloudflare Workers, Vercel Edge, and Deno Deploy work out of the box.",
	},
];

const capabilityGroups = [
	{ title: "Workbook core", items: ["Multiple sheets", "Defined names", "Properties", "1900 & 1904 dates"] },
	{ title: "Cell data", items: ["Strings & SST", "Numbers", "Dates", "Booleans", "Error codes"] },
	{ title: "Report styling", items: ["Fonts", "Solid fills", "Borders", "Alignment", "Number formats"] },
	{
		title: "Sheet structure",
		items: ["Merged cells", "Column widths", "Row heights", "Frozen panes", "Auto filters"],
	},
	{ title: "Formulas & notes", items: ["Cell formulas", "Array formulas", "Shared formulas", "Threaded comments"] },
	{ title: "Export & parser guards", items: ["CSV escaping", "Link sanitizing", "ZIP limits", "XML tag budgets"] },
];

function CodePreview({ filename, tag, lines, raw }: { filename: string; tag: string; lines: CodeToken[][]; raw: string }) {
	return (
		<figure className="xf-editor">
			<figcaption className="xf-editor__bar">
				<span className="xf-dot" aria-hidden="true" />
				<span className="xf-editor__name">{filename}</span>
				<span className="xf-editor__tag">{tag}</span>
				<span className="xf-editor__copy">
					<ArdoCopyButton code={raw} />
				</span>
			</figcaption>
			<pre className="xf-code">
				<code>
					{lines.map((line, i) => (
						<span className="xf-code__row" key={i}>
							<span className="xf-code__ln" aria-hidden="true">
								{i + 1}
							</span>
							<span className="xf-code__src">
								{line.length === 0
									? "\u00A0"
									: line.map((tok, j) => (
											<span key={j} className={tok.c ? `tok tok--${tok.c}` : undefined}>
												{tok.t}
											</span>
										))}
							</span>
						</span>
					))}
				</code>
			</pre>
		</figure>
	);
}

/* ------------------------------------------------------------------ */
/*  Page                                                              */
/* ------------------------------------------------------------------ */

export default function HomePage() {
	const version = config.project?.version ?? "2.4.6";

	// Scroll reveal: visible by default for SSR/no-JS, progressive on client.
	useEffect(() => {
		if (window.matchMedia("(prefers-reduced-motion: reduce)").matches) return;
		const root = document.querySelector<HTMLElement>(".xf");
		const targets = document.querySelectorAll<HTMLElement>("[data-reveal]");
		if (!root || !targets.length) return;
		root.classList.add("xf-js");
		const io = new IntersectionObserver(
			(entries, obs) => {
				for (const entry of entries) {
					if (entry.isIntersecting) {
						entry.target.classList.add("is-in");
						obs.unobserve(entry.target);
					}
				}
			},
			{ rootMargin: "0px 0px -8% 0px", threshold: 0.08 },
		);
		for (const el of targets) io.observe(el);
		return () => {
			io.disconnect();
			root.classList.remove("xf-js");
		};
	}, []);

	return (
		<div className="xf">
			{/* ============================ HERO ============================ */}
			<header className="xf-hero">
				<div className="xf-hero__grid" aria-hidden="true" />
				<div className="xf-hero__wash" aria-hidden="true" />

				<div className="xf-hero__copy">
					<p className="xf-formula">
						<span className="xf-formula__fx">fx</span>
						<span className="xf-formula__val">
							zero-dependency XLSX <span className="xf-formula__sep">·</span> v{version}
						</span>
					</p>

					<h1 className="xf-hero__title">
						<span className="xf-hero__line">Fast Excel files.</span>
						<span className="xf-hero__line xf-hero__line--accent">None of the weight.</span>
					</h1>

					<p className="xf-hero__lead">
						A strict-TypeScript XLSX reader and writer for Node 22+, browsers, and edge runtimes. Promise-based,
						tree-shakeable, and built for styled reports —{" "}
						<strong>up to 2.2× faster than SheetJS</strong> and <strong>4.8× faster than ExcelJS</strong> with
						zero runtime dependencies.
					</p>

					<div className="xf-hero__actions">
						<Link className="xf-btn xf-btn--primary" to="/guide/getting-started">
							Get started
							<ArrowRight size={17} aria-hidden="true" />
						</Link>
						<a className="xf-btn xf-btn--ghost" href="#benchmarks">
							<Gauge size={16} aria-hidden="true" />
							See benchmarks
						</a>
						<Link className="xf-btn xf-btn--bare" to="/guide/migration">
							Migrate from SheetJS
							<ArrowUpRight size={15} aria-hidden="true" />
						</Link>
					</div>

					<dl className="xf-proof">
						{proofItems.map((item) => (
							<div key={item.label} className="xf-proof__cell" data-cell={item.cell}>
								<dd>{item.value}</dd>
								<dt>{item.label}</dt>
							</div>
						))}
					</dl>
				</div>

				{/* Interactive Hero Workbench powered by ArdoTabs + ArdoCopyButton */}
				<div className="xf-shot">
					<div className="xf-workbench">
						<ArdoTabs defaultValue="styled">
							<ArdoTabList>
								<ArdoTab value="styled">Styled report</ArdoTab>
								<ArdoTab value="dense">Bulk dense read</ArdoTab>
								<ArdoTab value="csv">Safe CSV</ArdoTab>
							</ArdoTabList>
							<ArdoTabPanels>
								<ArdoTabPanel value="styled">
									<CodePreview
										filename="report-builder.ts"
										tag="65 ms · 50k cells"
										lines={styledCodeLines}
										raw={styledCodeRaw}
									/>
									<div className="xf-pipe" aria-hidden="true">
										<span className="xf-pipe__line" />
										<span className="xf-pipe__chip">await write()</span>
										<span className="xf-pipe__line" />
									</div>
									<figure className="xf-book" aria-label="Styled workbook output, Q2 solar report">
										<figcaption className="xf-book__bar">
											<span className="xf-book__file">Q2-report.xlsx</span>
											<span className="xf-book__sheet">Overview</span>
										</figcaption>
										<div className="xf-table" role="presentation">
											<div className="xf-table__cols" aria-hidden="true">
												<span className="xf-table__corner" />
												<span>A</span>
												<span>B</span>
												<span>C</span>
												<span>D</span>
											</div>
											<div className="xf-table__title">
												<span className="xf-table__rownum" aria-hidden="true">
													1
												</span>
												<span className="xf-table__titletext">Northstar Solar PPA · Q2 Report</span>
											</div>
											<div className="xf-table__row xf-table__row--head">
												<span className="xf-table__rownum" aria-hidden="true">
													2
												</span>
												<span>Month</span>
												<span>Plan</span>
												<span>Actual</span>
												<span>Settle</span>
											</div>
											{sheetRows.map((row, ri) => (
												<div
													className={`xf-table__row${row.selected ? " is-selected" : ""}`}
													key={row.cells[0]}
												>
													<span className="xf-table__rownum" aria-hidden="true">
														{ri + 3}
													</span>
													{row.cells.map((cell, ci) => (
														<span key={ci} className={row.negative?.includes(ci) ? "is-neg" : undefined}>
															{cell}
														</span>
													))}
												</div>
											))}
											<div className="xf-table__row xf-table__row--total">
												<span className="xf-table__rownum" aria-hidden="true">
													6
												</span>
												<span>Q2 Total</span>
												<span>39,700</span>
												<span>40,490</span>
												<span>39,370</span>
											</div>
										</div>
									</figure>
								</ArdoTabPanel>

								<ArdoTabPanel value="dense">
									<CodePreview
										filename="bulk-import.ts"
										tag="152 ms · 200k cells"
										lines={denseCodeLines}
										raw={denseCodeRaw}
									/>
									<div className="xf-pipe" aria-hidden="true">
										<span className="xf-pipe__line" />
										<span className="xf-pipe__chip">sheetToJson()</span>
										<span className="xf-pipe__line" />
									</div>
									<figure className="xf-book xf-book--output" aria-label="Parsed JSON rows preview">
										<figcaption className="xf-book__bar">
											<span className="xf-book__file">orders.json</span>
											<span className="xf-book__meta">20,000 rows · dense mode</span>
										</figcaption>
										<pre className="xf-out-pre">
											<code>{`[
  { "OrderID": "ORD-100000", "Category": "Electronics", "Total": 9.99 },
  { "OrderID": "ORD-100001", "Category": "Books",       "Total": 21.98 },
  { "OrderID": "ORD-100002", "Category": "Clothing",    "Total": 35.97 },
  // … 19,997 more typed rows
]`}</code>
										</pre>
									</figure>
								</ArdoTabPanel>

								<ArdoTabPanel value="csv">
									<CodePreview
										filename="safe-export.ts"
										tag="formula guard on"
										lines={csvCodeLines}
										raw={csvCodeRaw}
									/>
									<div className="xf-pipe" aria-hidden="true">
										<span className="xf-pipe__line" />
										<span className="xf-pipe__chip">sheetToCsv()</span>
										<span className="xf-pipe__line" />
									</div>
									<figure className="xf-book xf-book--output" aria-label="Formula-escaped CSV preview">
										<figcaption className="xf-book__bar">
											<span className="xf-book__file">export.csv</span>
											<span className="xf-book__meta">
												<ShieldCheck size={13} aria-hidden="true" />
												escaped by default
											</span>
										</figcaption>
										<pre className="xf-out-pre">
											<code>{`Customer,Note
"Acme Corp","Standard delivery"
"Untrusted","'=HYPERLINK(""https://bad.example"")"`}</code>
										</pre>
									</figure>
								</ArdoTabPanel>
							</ArdoTabPanels>
						</ArdoTabs>
					</div>
				</div>
			</header>

			{/* ======================= BENCHMARKS =========================== */}
			<section className="xf-section xf-bench" id="benchmarks" aria-labelledby="bench-title">
				<div className="xf-bench__top" data-reveal>
					<div className="xf-section__head xf-section__head--wide">
						<span className="xf-label">A · Measured performance</span>
						<h2 id="bench-title">
							Faster than the heavyweights — <em>and smaller files out</em>.
						</h2>
						<p>
							A linear XML scanner, slicing-by-8 CRC32, cached style registry, and optional array-backed{" "}
							<code>dense</code> sheets put xlsx-format ahead of SheetJS, ExcelJS, and single-purpose helpers on
							realistic 200k-cell workbooks.
						</p>
					</div>
					<div className="xf-bench__pill">
						<ArdoBadge variant="success">Node 24 · 200k cells · median of 5 runs</ArdoBadge>
					</div>
				</div>

				<div className="xf-bench__card" data-reveal>
					<ArdoTabs defaultValue="write">
						<ArdoTabList>
							{benchmarkSuites.map((suite) => (
								<ArdoTab key={suite.id} value={suite.id}>
									{suite.label}
								</ArdoTab>
							))}
						</ArdoTabList>
						<ArdoTabPanels>
							{benchmarkSuites.map((suite) => {
								const maxMs = Math.max(...suite.entries.map((e) => e.ms));
								const fastestMs = suite.entries[0].ms;
								return (
									<ArdoTabPanel key={suite.id} value={suite.id}>
										<div className="xf-bench__header">
											<div>
												<h3>{suite.title}</h3>
												<p className="xf-bench__workload">{suite.workload}</p>
											</div>
											<span className="xf-bench__headline">{suite.headline}</span>
										</div>

										<ol className="xf-bars" aria-label={suite.title}>
											{suite.entries.map((entry, idx) => {
												const pct = Math.max(6, (entry.ms / maxMs) * 100);
												const ratio = entry.ms / fastestMs;
												return (
													<li key={`${entry.name}-${entry.detail}`} className={`xf-bar xf-bar--${entry.tier}`}>
														<span className="xf-bar__row-num" aria-hidden="true">
															{idx + 1}
														</span>
														<div className="xf-bar__meta">
															<span className="xf-bar__name">{entry.name}</span>
															<span className="xf-bar__detail">{entry.detail}</span>
														</div>
														<div className="xf-bar__track" aria-hidden="true">
															<span className="xf-bar__fill" style={{ width: `${pct.toFixed(1)}%` }} />
														</div>
														<div className="xf-bar__stat">
															<span className="xf-bar__ms">{entry.ms.toFixed(1)} ms</span>
															{entry.extra ? (
																<span className="xf-bar__extra">{entry.extra}</span>
															) : idx > 0 ? (
																<span className="xf-bar__extra">{ratio.toFixed(1)}×</span>
															) : (
																<span className="xf-bar__extra xf-bar__extra--win">fastest</span>
															)}
														</div>
													</li>
												);
											})}
										</ol>
									</ArdoTabPanel>
								);
							})}
						</ArdoTabPanels>
					</ArdoTabs>

					<footer className="xf-bench__foot">
						<p>
							Measured on Node <code>v24.23.0</code> (Apple Silicon <code>darwin arm64</code>), median of 5 runs
							after 1 warmup (3 runs for ExcelJS writes) on identical compressed <code>.xlsx</code> inputs.{" "}
							<code>xlsx</code> 0.18.5 community omits styled write support.
						</p>
						<Link className="xf-case__link" to="/guide/why-xlsx-format#benchmarks">
							Full methodology
							<ArrowRight size={15} aria-hidden="true" />
						</Link>
					</footer>
				</div>
			</section>

			{/* ====================== WHY / COMPARISON ====================== */}
			<section className="xf-section xf-why" aria-labelledby="why-title">
				<div className="xf-section__head" data-reveal>
					<span className="xf-label">B · Honest comparison</span>
					<h2 id="why-title">
						Most apps don&rsquo;t need a <em>spreadsheet framework</em>.
					</h2>
					<p>
						If the job is modern XLSX, CSV, and polished report exports, xlsx-format keeps the fast, typed essentials
						in one zero-dependency package.
					</p>

					<aside className="xf-fit" aria-label="When to choose another library">
						<h3>When another tool fits better</h3>
						<ul>
							<li>
								<strong>Legacy formats</strong> (<code>.xls</code>, <code>.xlsb</code>, <code>.ods</code>,
								Numbers) → use <strong>SheetJS</strong>.
							</li>
							<li>
								<strong>Charts, images, data validation, or multi-million-row streaming</strong> → use{" "}
								<strong>ExcelJS</strong>.
							</li>
						</ul>
					</aside>
				</div>

				<div className="xf-matrix" data-reveal role="table" aria-label="Library comparison">
					<div className="xf-matrix__head" role="row">
						<span role="columnheader">Decision point</span>
						{comparisonColumns.map((col, i) => (
							<span key={col} role="columnheader" className={i === 0 ? "is-primary" : undefined}>
								{col}
							</span>
						))}
					</div>
					{comparisonRows.map((row) => (
						<div className="xf-matrix__row" role="row" key={row.label}>
							<span role="rowheader">{row.label}</span>
							{row.values.map((value, i) => (
								<span key={i} role="cell" className={i === row.win ? "is-win" : "is-rival"}>
									{i === row.win ? (
										<Check size={14} aria-hidden="true" strokeWidth={3} />
									) : (
										<Minus size={13} aria-hidden="true" className="xf-matrix__minus" />
									)}
									{value}
								</span>
							))}
						</div>
					))}
				</div>
			</section>

			{/* ========================= USE CASES ========================= */}
			<section className="xf-section xf-cases" aria-labelledby="cases-title">
				<div className="xf-section__head xf-section__head--wide" data-reveal>
					<span className="xf-label">C · Built for export work</span>
					<h2 id="cases-title">One lean layer for the places spreadsheets actually show up.</h2>
				</div>

				<ol className="xf-cases__list">
					{useCases.map((useCase) => (
						<li className="xf-case" key={useCase.id} data-reveal>
							<span className="xf-case__id" aria-hidden="true">
								{useCase.id}
							</span>
							<div className="xf-case__body">
								<h3>{useCase.title}</h3>
								<p>{useCase.body}</p>
							</div>
							<Link className="xf-case__link" to={useCase.link}>
								{useCase.linkText}
								<ArrowRight size={15} aria-hidden="true" />
							</Link>
						</li>
					))}
				</ol>
			</section>

			{/* ========================== RUNTIME ========================== */}
			<section className="xf-section xf-runtime" aria-labelledby="runtime-title">
				<div className="xf-section__head" data-reveal>
					<span className="xf-label">D · Runs where your app runs</span>
					<h2 id="runtime-title">No Node-only core. No browser-only fork.</h2>
					<p>
						xlsx-format reads and writes in-memory sources: <code>Uint8Array</code>, <code>ArrayBuffer</code>,
						Node <code>Buffer</code>, base64, CSV text, and HTML tables. Pair it with whatever I/O you already use.
					</p>
				</div>

				<div className="xf-runtime__cards">
					{runtimes.map((rt) => {
						const Icon = rt.icon;
						return (
							<article className="xf-rt" key={rt.tag} data-reveal>
								<div className="xf-rt__head">
									<span className="xf-rt__tag">{rt.tag}</span>
									<span className="xf-rt__icon" aria-hidden="true">
										<Icon size={17} strokeWidth={2} />
									</span>
								</div>
								<h3>{rt.title}</h3>
								<p>{rt.body}</p>
							</article>
						);
					})}
				</div>
			</section>

			{/* ======================== CAPABILITIES ======================= */}
			<section className="xf-section xf-caps" aria-labelledby="caps-title">
				<div className="xf-section__head xf-section__head--wide" data-reveal>
					<span className="xf-label">E · Feature surface</span>
					<h2 id="caps-title">Production spreadsheet power, kept deliberately focused.</h2>
				</div>

				<div className="xf-caps__grid">
					{capabilityGroups.map((group, i) => (
						<article
							className="xf-cap"
							key={group.title}
							data-reveal
							data-cell={`${"ABC"[i % 3]}${Math.floor(i / 3) + 1}`}
						>
							<h3>{group.title}</h3>
							<ul>
								{group.items.map((item) => (
									<li key={item}>{item}</li>
								))}
							</ul>
						</article>
					))}
				</div>
			</section>

			{/* ========================= FINAL CTA ========================= */}
			<section className="xf-cta-band" aria-labelledby="cta-title" data-reveal>
				<div className="xf-cta-band__grid" aria-hidden="true" />
				<div className="xf-cta-band__inner">
					<div>
						<span className="xf-label xf-label--invert">Install the faster, smaller layer</span>
						<h2 id="cta-title">Ship async XLSX without the bundle tax.</h2>
						<p>
							Zero runtime dependencies, 1,186 passing tests, strict TypeScript types, and identical ESM across
							Node 22+, browsers, and the edge.
						</p>
						<div className="xf-cta-band__links">
							<Link className="xf-btn xf-btn--accent" to="/guide/getting-started">
								Create your first workbook
								<Download size={17} aria-hidden="true" />
							</Link>
							<Link className="xf-btn xf-btn--invert-ghost" to="/api-reference">
								Explore API reference
								<ArrowRight size={16} aria-hidden="true" />
							</Link>
						</div>
					</div>
					<div className="xf-cta-band__action">
						<div className="xf-pm-wrap">
							<ArdoPackageManagers pkg="xlsx-format" />
						</div>
					</div>
				</div>
			</section>
		</div>
	);
}
