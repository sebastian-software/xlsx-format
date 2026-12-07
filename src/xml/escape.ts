/** Lookup table mapping XML named entities to their decoded characters */
const encodings: Record<string, string> = {
	"&quot;": '"',
	"&apos;": "'",
	"&gt;": ">",
	"&lt;": "<",
	"&amp;": "&",
};

/** Reverse lookup: special characters to their XML entity representations */
const XML_ESCAPE_MAP: Record<string, string> = {
	'"': "&quot;",
	"'": "&apos;",
	">": "&gt;",
	"<": "&lt;",
	"&": "&amp;",
};

// Matches XML named entities (&quot; etc.) and numeric character references (&#x1A; or &#26;)
const encregex = /&(?:quot|apos|gt|lt|amp|#(?:x([\da-f]+)|(\d+)));/gi;
// Matches OOXML-style escaped Unicode characters like _x0020_ (underscore-hex encoding)
const coderegex = /_x([\da-fA-F]{4})_/g;
// Matches the leading underscore of literal text that would otherwise be interpreted as an OOXML escape on read.
const literalCoderegex = /_(?=x[\da-fA-F]{4}_)/g;

// Combined single-pass regex for XML special chars and illegal control chars
// eslint-disable-next-line no-control-regex
const xmlEscapeSinglePassRegex = /[&<>'"\u0000-\u0008\u000b-\u001f\uFFFE\uFFFF]/g;
// Non-global test regex for fast bailout on plain strings
// eslint-disable-next-line no-control-regex
const xmlEscapeTestRegex = /[&<>'"\u0000-\u0008\u000b-\u001f\uFFFE\uFFFF]/;

/**
 * Check whether a number is a character allowed by the XML 1.0 Char production.
 * XML excludes surrogate code points and values outside the listed ranges.
 */
function isValidXmlCodePoint(codePoint: number): boolean {
	return (
		codePoint === 0x9 ||
		codePoint === 0xa ||
		codePoint === 0xd ||
		(codePoint >= 0x20 && codePoint <= 0xd7ff) ||
		(codePoint >= 0xe000 && codePoint <= 0xfffd) ||
		(codePoint >= 0x10000 && codePoint <= 0x10ffff)
	);
}

function decodeXmlText(text: string): string {
	const hasEntity = text.indexOf("&") !== -1;
	const hasCode = text.indexOf("_x") !== -1;
	if (!hasEntity && !hasCode) {
		return text;
	}
	let out = text;
	if (hasEntity) {
		out = out.replace(encregex, (entity, hex, decimal) => {
			if (encodings[entity]) {
				return encodings[entity];
			}
			const codePoint = Number.parseInt(hex || decimal, hex ? 16 : 10);
			return isValidXmlCodePoint(codePoint) ? String.fromCodePoint(codePoint) : entity;
		});
	}
	if (hasCode || out.indexOf("_x") !== -1) {
		out = out.replace(coderegex, (_match, code) => String.fromCharCode(parseInt(code, 16)));
	}
	return out;
}

function rawUnescapeXml(text: string): string {
	const firstStart = text.indexOf("<![CDATA[");
	if (firstStart === -1) {
		return decodeXmlText(text);
	}
	const chunks: string[] = [];
	let offset = 0;
	let start = firstStart;
	for (;;) {
		const end = text.indexOf("]]>", start + 9);
		if (end === -1) {
			break;
		}
		chunks.push(decodeXmlText(text.slice(offset, start)), text.slice(start + 9, end));
		offset = end + 3;
		start = text.indexOf("<![CDATA[", offset);
		if (start === -1) {
			break;
		}
	}
	const tail = decodeXmlText(text.slice(offset));
	if (!chunks.length) {
		return tail;
	}
	chunks.push(tail);
	return chunks.join("");
}

/**
 * Unescape XML entities in a string. Optionally normalize line endings for XLSX.
 * @param text - XML-encoded text to unescape
 * @param xlsx - when true, normalize \r\n line endings to \n
 * @returns the unescaped string
 */
export function unescapeXml(text: string, xlsx?: boolean): string {
	const out = rawUnescapeXml(text);
	return xlsx && out.indexOf("\r") !== -1 ? out.replace(/\r\n/g, "\n") : out;
}

/**
 * Escape a string for safe inclusion as XML text content.
 * Replaces &, <, >, ', " with named entities, and encodes illegal
 * control characters using OOXML _xHHHH_ notation.
 * @param text - plain text to escape
 * @returns XML-safe string
 */
export function escapeXml(text: string): string {
	const hasCode = text.indexOf("_x") !== -1;
	const needsEscape = xmlEscapeTestRegex.test(text);
	if (!hasCode && !needsEscape) {
		return text;
	}
	// A literal _xHHHH_ would be decoded as an OOXML escape during a roundtrip.
	// Escaping its leading underscore as _x005F_ before encoding control chars
	// ensures control-char escapes emitted below are not double-escaped.
	let str = hasCode ? text.replace(literalCoderegex, "_x005F_") : text;
	if (needsEscape) {
		str = str.replace(
			xmlEscapeSinglePassRegex,
			(char) => XML_ESCAPE_MAP[char] ?? "_x" + ("000" + char.charCodeAt(0).toString(16)).slice(-4) + "_",
		);
	}
	return str;
}

/**
 * Escape a string for use in XML tag names.
 * In addition to standard XML escaping, spaces are encoded as _x0020_.
 * @param text - raw tag name text
 * @returns escaped tag name suitable for XML
 */
export function escapeXmlTag(text: string): string {
	return escapeXml(text).replace(/ /g, "_x0020_");
}

// Combined single-pass regex for HTML special characters and ASCII control chars
// eslint-disable-next-line no-control-regex
const htmlEscapeSinglePassRegex = /[&<>'"\u0000-\u001f]/g;
// eslint-disable-next-line no-control-regex
const htmlEscapeTestRegex = /[&<>'"\u0000-\u001f]/;

/**
 * Escape a string for HTML output.
 * Replaces XML-special characters with entities, converts newlines to <br/>,
 * and encodes remaining control characters as hex character references.
 * @param text - plain text to escape for HTML
 * @returns HTML-safe string
 */
export function escapeHtml(text: string): string {
	if (!htmlEscapeTestRegex.test(text)) {
		return text;
	}
	return text.replace(htmlEscapeSinglePassRegex, (char) => {
		const mapped = XML_ESCAPE_MAP[char];
		if (mapped !== undefined) {
			return mapped;
		}
		if (char === "\n") {
			return "<br/>";
		}
		return "&#x" + ("000" + char.charCodeAt(0).toString(16)).slice(-4) + ";";
	});
}

/** Pre-compiled entity patterns paired with their replacement characters for HTML decoding */
const entities: [RegExp, string][] = [
	["nbsp", " "],
	["middot", "\u00B7"],
	["quot", '"'],
	["apos", "'"],
	["gt", ">"],
	["lt", "<"],
	["amp", "&"], // &amp; must be last so earlier replacements don't get double-decoded
].map(([name, ch]) => [new RegExp("&" + name + ";", "gi"), ch]);

/**
 * Decode an HTML string to plain text.
 * Strips tags, collapses whitespace, converts <br> to newlines,
 * and decodes named HTML entities.
 * @param str - HTML string to decode
 * @returns decoded plain text
 */
export function htmlDecode(str: string): string {
	let result = str
		.replace(/^[\t\n\r ]+/, "") // trim leading whitespace
		.replace(/(^|[^\t\n\r ])[\t\n\r ]+$/, "$1") // trim trailing whitespace (preserve last non-ws char)
		.replace(/>\s+/g, ">") // collapse whitespace after closing brackets
		.replace(/\b\s+</g, "<") // collapse whitespace before opening brackets
		.replace(/[\t\n\r ]+/g, " ") // normalize internal whitespace to single spaces
		.replace(/<\s*br\s*\/?>/gi, "\n") // convert <br> / <BR/> variants to newlines
		.replace(/<[^<>]*>/g, ""); // strip all remaining HTML tags
	for (let i = 0; i < entities.length; ++i) {
		result = result.replace(entities[i][0], entities[i][1]);
	}
	return result;
}
