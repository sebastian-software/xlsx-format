import { firstElement, scanElements } from "../xml/scan.js";

/** Find all complete elements by local name, ignoring namespace prefixes. */
export function matchXmlTagGlobal(xml: string, names: string | readonly string[]): string[] | null {
	const matches = Array.from(scanElements(xml, names), ({ start, end }) => xml.slice(start, end));
	return matches.length ? matches : null;
}

/** Find the first complete element by local name, ignoring namespace prefixes. */
export function matchXmlTagFirst(xml: string, name: string): string | null {
	const match = firstElement(xml, name);
	return match ? xml.slice(match.start, match.end) : null;
}
