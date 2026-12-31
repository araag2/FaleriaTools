// Entries (the site's nested text format) <-> the plain text shown in the editor:
// paragraphs separated by a blank line, "- item" lines for a bullet list, "- **Name:** text" lines for a list of facts,
// "## Name" for a named section, which goes on until the next one or a line with "---", "![caption](url)" for a picture, and lines that start with "|" for a table (see below).
// A paragraph lines up with the one above it, unless it starts with a tab or a few spaces: that is stored as an em space, which every page shows as an indent.

/** Ends a named section: what follows belongs to the text around it again. */
export const SECTION_END = "---";
const SECTION_END_LINES = /^[^\S\n]*-{3,}[^\S\n]*$/gm;

const IMAGE_LINE = /^!\[([^\]\n]*)\]\(([^()\s]+)\)$/;

export const hasOnly = (obj, keys) => Object.keys(obj).every(k => keys.includes(k));
export const isObject = val => typeof val === "object" && val !== null && !Array.isArray(val);
const isPlainText = val => typeof val === "string" && val !== "" && val === val.trim() && !val.includes("\n") && !/^(- |## |!\[|\||-{3,}$)/.test(val);

export const pictureEntry = (url, title = "") => ({type: "image", href: {type: "external", url}, ...(title ? {title} : {})});

/** The web address of a picture entry (a link, or a file in homebrew/images), else null. */
export const pictureUrl = ent => isObject(ent) && ent.type === "image" && isObject(ent.href) && ent.href.type === "external" && typeof ent.href.url === "string"
	? ent.href.url
	: null;

function pictureToLine (ent) {
	const url = pictureUrl(ent);
	if (url === null || !hasOnly(ent, ["type", "href", "title"]) || !hasOnly(ent.href, ["type", "url"])) return null;
	if ("title" in ent && (typeof ent.title !== "string" || !ent.title)) return null;
	const line = `![${ent.title ?? ""}](${url})`;
	return IMAGE_LINE.test(line) ? line : null;
}

// A list of facts, as the backgrounds start with: "Languages: Two of your choice"
const FACTS_STYLE = "list-hang-notitle";
const FACT_LINE = /^\*\*([^*]+:)\*\* (.+)$/;
const isFacts = ent => ent.style === FACTS_STYLE && hasOnly(ent, ["type", "style", "items"]) && ent.items?.length
	&& ent.items.every(it => isObject(it) && hasOnly(it, ["type", "name", "entry"]) && it.type === "item" && isPlainText(it.entry) && FACT_LINE.test(`**${it.name}** ${it.entry}`));

// ----- Tables -----
//
//   Table: Exhaustion             the caption, which can be left out
//   | Level | Effect |
//   |:-1-:|-11-|                  the columns, only if they aren't as they would be by themselves: "-" is on the left, ":-:" centered, "-:" on the right,
//   | 1 | Speed halved |          with a width in twelfths of the page

const CAPTION_LINE = /^Table: *(.+)$/;
const COLUMN_CELL = /^(:?)-+(\d+(?:\.\d+)?)?-*(:?)$/;
/** Tables stand on their own: a blank line around them isn't needed. */
const TABLES = /^(?:Table:[^\n]*\n)?(?:[^\S\n]*\|[^\n]*(?:\n|$))+/gm;
const isTable = lines => lines[CAPTION_LINE.test(lines[0]) ? 1 : 0]?.startsWith("|");

/** The cells of a line. A "|" inside {@...} belongs to the tag. */
function splitCells (line) {
	const out = [""];
	let depth = 0;
	for (const char of line.replace(/^\|/, "").replace(/\|\s*$/, "")) {
		depth = Math.max(0, depth + (char === "{") - (char === "}"));
		if (char === "|" && !depth) out.push("");
		else out[out.length - 1] += char;
	}
	return out.map(it => it.trim());
}

/** Columns that only have something short, such as a number or a die, are narrow and centered. The others share the rest. */
function usualColumns (width, rows) {
	const isNarrow = Array.from({length: width}, (_, i) => width > 1 && rows.length > 0 && rows.every(it => withoutTags(it[i]).length <= 6));
	const narrow = isNarrow.filter(Boolean).length;
	const wide = width - narrow;
	const each = wide ? narrow * 2 + wide * 3 <= 12 ? 2 : 1 : 0; // the width of a narrow one
	const share = (all, count, i) => Math.max(1, Math.floor(all / count) + (i >= count - all % count ? 1 : 0));
	let [atNarrow, atWide] = [0, 0];
	return isNarrow.map(it => ({width: `${it ? wide ? each : share(12, narrow, atNarrow++) : share(12 - narrow * each, wide, atWide++)}`, align: it ? "center" : ""}));
}
const toStyle = ({width, align}) => `col-${width.replace(".", "-")}${align ? ` text-${align}` : ""}`;
const fromStyle = style => {
	const [, width, align = ""] = /^col-(\d+(?:-\d+)?)(?: text-(center|right))?$/.exec(style) ?? [];
	return width ? {width: width.replace("-", "."), align} : null;
};
const toColumnCell = ({width, align}) => `${align === "center" ? ":" : ""}-${width}-${align ? ":" : ""}`;

function linesToTable (lines) {
	const caption = CAPTION_LINE.exec(lines[0])?.[1];
	const [colLabels, ...rows] = lines.slice(caption ? 1 : 0).map(splitCells);
	const cells = rows[0]?.map(it => COLUMN_CELL.exec(it));
	const columns = cells?.every(Boolean) ? cells : null;
	if (columns) rows.shift();
	const width = Math.max(colLabels.length, ...rows.map(it => it.length));
	const fill = row => [...row, ...Array(width - row.length).fill("")];
	const filled = rows.map(fill);
	const styles = usualColumns(width, filled).map((usual, i) => {
		if (!columns?.[i]) return toStyle(usual);
		const [, left, own, right] = columns[i];
		return toStyle({width: own ?? usual.width, align: left && right ? "center" : right ? "right" : ""});
	});
	return {type: "table", ...(caption ? {caption} : {}), colLabels: fill(colLabels), colStyles: styles, rows: filled};
}

/** A table as text, or null if it has more than that, such as cells to roll on. */
function tableToText (ent) {
	const {caption, colLabels, colStyles, rows} = ent;
	const isCell = it => typeof it === "string" && it === it.trim() && !it.includes("\n");
	const isRow = it => Array.isArray(it) && it.length === colLabels.length && it.every(isCell);
	if (!hasOnly(ent, ["type", "caption", "colLabels", "colStyles", "rows"]) || !Array.isArray(colLabels) || !colLabels.length || !Array.isArray(colStyles) || !Array.isArray(rows) || ![colLabels, ...rows].every(isRow)) return null;
	if (caption !== undefined && !(isCell(caption) && caption)) return null;
	const columns = colStyles.map(it => typeof it === "string" ? fromStyle(it) : null);
	if (columns.includes(null)) return null;
	const isUsual = usualColumns(colLabels.length, rows).map(toStyle).join() === colStyles.join();
	const toLine = cells => `| ${cells.join(" | ")} |`;
	const lines = [...(caption ? [`Table: ${caption}`] : []), toLine(colLabels), ...(isUsual ? [] : [`|${columns.map(toColumnCell).join("|")}|`]), ...rows.map(toLine)];
	// It has to come back the same: a cell could have a "|" of its own, or look like something else
	const again = linesToTable(lines);
	return ["caption", "colLabels", "colStyles", "rows"].every(k => JSON.stringify(again[k]) === JSON.stringify(ent[k])) ? lines.join("\n") : null;
}

// ----- Paragraphs, lists and sections -----

export const INDENT = "\u2003";
const INDENTED = /^(?: {2,}|\t|\u2003)/;

/** One paragraph, simple list or picture as text, else null. */
function blockToText (ent) {
	if (isPlainText(typeof ent === "string" && ent.startsWith(INDENT) ? ent.slice(1) : ent)) return ent;
	if (!isObject(ent)) return null;
	if (ent.type === "list" && hasOnly(ent, ["type", "items"]) && ent.items?.length && ent.items.every(isPlainText)) return ent.items.map(it => `- ${it}`).join("\n");
	if (ent.type === "table") return tableToText(ent);
	if (ent.type === "list" && isFacts(ent)) return ent.items.map(it => `- **${it.name}** ${it.entry}`).join("\n");
	return pictureToLine(ent);
}

/** Entries as text, or null if they use anything beyond the format above. */
export function entriesToText (entries) {
	if (entries == null) return "";
	if (!Array.isArray(entries)) return null;
	const out = [];
	let isInSection = false;
	for (const ent of entries) {
		const isSection = isObject(ent) && ent.type === "entries" && hasOnly(ent, ["type", "name", "entries"]) && isPlainText(ent.name) && Array.isArray(ent.entries);
		const blocks = isSection ? [`## ${ent.name}`, ...ent.entries.map(blockToText)] : [blockToText(ent)];
		if (blocks.includes(null)) return null;
		if (!isSection && isInSection) out.push(SECTION_END);
		out.push(...blocks);
		isInSection = isSection;
	}
	return out.join("\n\n");
}

export function textToEntries (text) {
	const out = [];
	let target = out;
	for (const block of text.replace(/\r\n/g, "\n").replace(SECTION_END_LINES, `\n${SECTION_END}\n`).replace(TABLES, "\n$&\n").split(/\n\s*\n/)) {
		const rawLines = block.split(/\r?\n/).filter(line => line.trim());
		let lines = rawLines.map(line => line.trim());
		if (lines[0] === SECTION_END) {
			target = out;
			continue;
		}
		if (lines[0]?.startsWith("## ")) {
			const section = {type: "entries", name: lines[0].slice(3).trim(), entries: []};
			out.push(section);
			target = section.entries;
			lines = lines.slice(1);
		}
		if (!lines.length) continue;

		const picture = lines.length === 1 && IMAGE_LINE.exec(lines[0]);
		if (picture) target.push(pictureEntry(picture[2], picture[1]));
		else if (isTable(lines)) target.push(linesToTable(lines));
		else if (lines[0].startsWith("- ")) {
			const items = [];
			for (const line of lines) {
				if (line.startsWith("- ")) items.push(line.slice(2).trim());
				else items[items.length - 1] += ` ${line}`; // a wrapped item
			}
			const facts = items.map(it => FACT_LINE.exec(it));
			target.push(facts.every(Boolean) ? {type: "list", style: FACTS_STYLE, items: facts.map(([, name, entry]) => ({type: "item", name, entry}))} : {type: "list", items});
		} else target.push(`${INDENTED.test(rawLines.at(-lines.length)) ? INDENT : ""}${lines.join(" ")}`);
	}
	return out;
}

/** Text without the site's {@tags}, for summaries. */
export const withoutTags = txt => txt
	.replace(/\{@atkr? ([^{}]*)\}/g, (_, kinds) => `${kinds.includes("m") ? "Melee" : "Ranged"} attack:`)
	.replace(/\{@hit (\d+)\}/g, "+$1")
	.replace(/\{@h\}/g, "Hit: ")
	.replace(/\{@recharge ?(\d?)\}/g, (_, from) => `(Recharge ${from && from !== "6" ? `${from}–6` : "6"})`)
	.replace(/\{@(\w+) ([^{}]*)\}/g, (_, tag, rest) => {
		const parts = rest.split("|");
		return (LINK_TAGS.has(tag) && parts[2]) || parts[0]; // {@spell name|source|shown text}
	});
const LINK_TAGS = new Set(["spell", "item", "creature", "condition", "disease", "status", "feat", "background", "race", "class", "optfeature", "reward", "variantrule", "trap", "hazard", "object", "action", "skill", "sense", "language", "vehicle", "psionic", "cult", "boon"]);

/** The same JSON, with every text in it changed by `fn`. */
export function mapTexts (val, fn) {
	if (typeof val === "string") return fn(val);
	if (Array.isArray(val)) return val.map(it => mapTexts(it, fn));
	return isObject(val) ? Object.fromEntries(Object.entries(val).map(([k, v]) => [k, mapTexts(v, fn)])) : val;
}

/** The same JSON, with every mention of one of the names in `from` replaced, except in links: "the goblin" -> "Strahd". */
export function renameIn (val, from, to) {
	const regex = new RegExp(`(?<!\\{@\\w+ [^{}]*)(?<![\\w-])(?:${from.map(it => RegExp.escape(it)).join("|")})(?![\\w-])`, "gi");
	return mapTexts(val, txt => txt.replace(regex, (it, at) => {
		const isStart = /^the /i.test(it) ? it.startsWith("T") : /(^|[.!?:]\s+)$/.test(txt.slice(0, at));
		return isStart ? to[0].toUpperCase() + to.slice(1) : to;
	}));
}
