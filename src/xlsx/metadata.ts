import { scanTags } from "../xml/scan.js";
import { parseXmlTag, XML_HEADER } from "../xml/parser.js";

/** Parsed metadata structure from metadata.xml */
export interface XLMeta {
	/** Registered metadata type definitions */
	Types: { name: string; offsets?: number[] }[];
	/** Cell-level metadata references (metatype=1) */
	Cell: { type: string; index: number }[];
	/** Value-level metadata references (metatype=0) */
	Value: { type: string; index: number }[];
}

/**
 * Parse metadata XML (ECMA-376 18.9 / MS-XLSX extensions).
 *
 * Metadata provides additional cell-level information such as dynamic array
 * properties (XLDAPR) and rich data types. The XML contains:
 * - metadataTypes: type definitions
 * - futureMetadata: type-specific data (e.g. rich value offsets)
 * - cellMetadata / valueMetadata: per-cell type+index references
 *
 * @param data - Raw XML string of metadata.xml
 * @param opts - Parsing options
 * @returns Parsed metadata structure
 */
export function parseMetadataXml(data: string, _opts?: any): XLMeta {
	const out: XLMeta = { Types: [], Cell: [], Value: [] };
	if (!data) {
		return out;
	}

	// metatype tracks which section we're in: 2=none, 1=cellMetadata, 0=valueMetadata
	let metatype = 2;
	let lastmeta: any;

	const typesByName = new Map<string, XLMeta["Types"][number]>();
	for (const tag of scanTags(data)) {
		if (tag.closing) {
			if (tag.name === "cellMetadata" || tag.name === "valueMetadata") {
				metatype = 2;
			}
			if (tag.name === "futureMetadata") {
				lastmeta = undefined;
			}
			continue;
		}
		const attrs = parseXmlTag(data.slice(tag.start, tag.end));
		switch (tag.name) {
			case "metadataType": {
				const type = { name: attrs.name };
				out.Types.push(type);
				typesByName.set(type.name, type);
				break;
			}
			case "futureMetadata":
				lastmeta = typesByName.get(attrs.name);
				break;
			case "rc": {
				const type = out.Types[attrs.t - 1];
				if (type && metatype !== 2) {
					const entries = metatype === 1 ? out.Cell : out.Value;
					entries.push({ type: type.name, index: +attrs.v });
				}
				break;
			}
			case "cellMetadata":
				metatype = tag.selfClosing ? 2 : 1;
				break;
			case "valueMetadata":
				metatype = tag.selfClosing ? 2 : 0;
				break;
			case "rvb":
				if (lastmeta) {
					(lastmeta.offsets ??= []).push(+attrs.i);
				}
				break;
		}
	}
	return out;
}

/**
 * Write minimal metadata XML for dynamic array support.
 *
 * Generates the XLDAPR (Dynamic Array Properties) metadata type that Excel
 * requires for spill-range formulas. The metadata declares a single type
 * and a single cell metadata entry referencing it.
 *
 * @returns Complete metadata.xml string
 */
export function writeMetadataXml(): string {
	const o: string[] = [XML_HEADER];
	o.push(
		'<metadata xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main" xmlns:xlrd="http://schemas.microsoft.com/office/spreadsheetml/2017/richdata" xmlns:xda="http://schemas.microsoft.com/office/spreadsheetml/2017/dynamicarray">\n' +
			'  <metadataTypes count="1">\n' +
			'    <metadataType name="XLDAPR" minSupportedVersion="120000" copy="1" pasteAll="1" pasteValues="1" merge="1" splitFirst="1" rowColShift="1" clearFormats="1" clearComments="1" assign="1" coerce="1" cellMeta="1"/>\n' +
			"  </metadataTypes>\n" +
			'  <futureMetadata name="XLDAPR" count="1">\n' +
			"    <bk>\n" +
			"      <extLst>\n" +
			'        <ext uri="{bdbb8cdc-fa1e-496e-a857-3c3f30c029c3}">\n' +
			'          <xda:dynamicArrayProperties fDynamic="1" fCollapsed="0"/>\n' +
			"        </ext>\n" +
			"      </extLst>\n" +
			"    </bk>\n" +
			"  </futureMetadata>\n" +
			'  <cellMetadata count="1">\n' +
			"    <bk>\n" +
			'      <rc t="1" v="0"/>\n' +
			"    </bk>\n" +
			"  </cellMetadata>\n" +
			"</metadata>",
	);
	return o.join("");
}
