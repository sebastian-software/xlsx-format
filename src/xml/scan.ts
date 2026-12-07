/** Offsets into the original markup. End offsets are exclusive. */
interface MarkupTag {
	name: string;
	start: number;
	end: number;
	closing: boolean;
	selfClosing: boolean;
}

interface MarkupElement extends MarkupTag {
	contentStart: number;
	contentEnd: number;
}

const tagName = /[\w:.-]/;
const tagNameEnd = /[\s/>]/;

/** Scan each tag once. Comments and CDATA cannot introduce element boundaries. */
export function* scanTags(data: string, html = false): Generator<MarkupTag> {
	let cursor = 0;
	while (cursor < data.length) {
		const start = data.indexOf("<", cursor);
		if (start === -1) {
			return;
		}
		cursor = start + 1;
		const terminator = data.startsWith("<!--", start)
			? "-->"
			: data.startsWith("<![CDATA[", start)
				? "]]>"
				: !html && data.startsWith("<?", start)
					? "?>"
					: undefined;
		if (terminator) {
			const end = data.indexOf(terminator, start + terminator.length + 1);
			if (end === -1) {
				return;
			}
			cursor = end + terminator.length;
			continue;
		}

		const closing = data[cursor] === "/";
		const nameStart = closing ? ++cursor : cursor;
		while (cursor < data.length && tagName.test(data[cursor])) {
			++cursor;
		}
		if (cursor === nameStart || !tagNameEnd.test(data[cursor] ?? "")) {
			continue;
		}
		const qualifiedName = data.slice(nameStart, cursor);
		const name = html ? qualifiedName.toLowerCase() : qualifiedName.slice(qualifiedName.lastIndexOf(":") + 1);
		let quote = "";
		for (; cursor < data.length; ++cursor) {
			const character = data[cursor];
			if (character === "<" && (!quote || !html)) {
				break;
			}
			if (quote) {
				if (character === quote) {
					quote = "";
				}
			} else if (character === '"' || character === "'") {
				quote = character;
			} else if (character === ">") {
				const selfClosing = data[cursor - 1] === "/";
				yield { name, start, end: ++cursor, closing, selfClosing };
				break;
			}
		}
	}
}

/** Find disjoint elements in document order without searching ahead for each opener. */
export function* scanElements(
	data: string,
	names: string | readonly string[],
	html = false,
	stopAtClosingTag?: string,
): Generator<MarkupElement> {
	let open: MarkupTag | undefined;
	let depth = 0;
	for (const tag of scanTags(data, html)) {
		if (tag.closing && tag.name === stopAtClosingTag) {
			return;
		}
		if (typeof names === "string" ? tag.name !== names : !names.includes(tag.name)) {
			continue;
		}
		if (open) {
			if (tag.name !== open.name) {
				continue;
			}
			if (tag.closing) {
				if (--depth === 0) {
					yield { ...open, end: tag.end, contentStart: open.end, contentEnd: tag.start };
					open = undefined;
				}
			} else if (!tag.selfClosing) {
				++depth;
			}
		} else if (!tag.closing) {
			if (tag.selfClosing) {
				yield { ...tag, contentStart: tag.end, contentEnd: tag.end };
			} else {
				open = tag;
				depth = 1;
			}
		}
	}
}

export function firstElement(data: string, names: string | readonly string[], html = false): MarkupElement | undefined {
	const result = scanElements(data, names, html).next();
	return result.done ? undefined : result.value;
}

export function elementText(data: string, names: string | readonly string[]): string | undefined {
	const element = firstElement(data, names);
	return element && data.slice(element.contentStart, element.contentEnd);
}
