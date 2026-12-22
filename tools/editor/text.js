// Entries (the site's nested text format) <-> the plain text shown in the editor:
// paragraphs separated by a blank line, "- item" lines for a bullet list, "## Name" for a named section, "![caption](url)" for a picture.

const IMAGE_LINE = /^!\[([^\]\n]*)\]\(([^()\s]+)\)$/;

const hasOnly = (obj, keys) => Object.keys(obj).every(k => keys.includes(k));
const isObject = val => typeof val === "object" && val !== null && !Array.isArray(val);
const isPlainText = val => typeof val === "string" && val !== "" && val === val.trim() && !val.includes("\n") && !/^(- |## |!\[)/.test(val);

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

/** One paragraph, simple list or picture as text, else null. */
function blockToText (ent) {
	if (isPlainText(ent)) return ent;
	if (!isObject(ent)) return null;
	if (ent.type === "list" && hasOnly(ent, ["type", "items"]) && ent.items?.length && ent.items.every(isPlainText)) return ent.items.map(it => `- ${it}`).join("\n");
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
		// Text after a section would become part of it
		if (!isSection && isInSection) return null;
		const blocks = isSection ? [`## ${ent.name}`, ...ent.entries.map(blockToText)] : [blockToText(ent)];
		if (blocks.includes(null)) return null;
		out.push(...blocks);
		isInSection = isSection;
	}
	return out.join("\n\n");
}

export function textToEntries (text) {
	const out = [];
	let target = out;
	for (const block of text.trim().split(/\n[ \t]*\n/)) {
		let lines = block.split(/\r?\n/).map(line => line.trim()).filter(Boolean);
		if (lines[0]?.startsWith("## ")) {
			const section = {type: "entries", name: lines[0].slice(3).trim(), entries: []};
			out.push(section);
			target = section.entries;
			lines = lines.slice(1);
		}
		if (!lines.length) continue;

		const picture = lines.length === 1 && IMAGE_LINE.exec(lines[0]);
		if (picture) target.push(pictureEntry(picture[2], picture[1]));
		else if (lines[0].startsWith("- ")) {
			const items = [];
			for (const line of lines) {
				if (line.startsWith("- ")) items.push(line.slice(2).trim());
				else items[items.length - 1] += ` ${line}`; // a wrapped item
			}
			target.push({type: "list", items});
		} else target.push(lines.join(" "));
	}
	return out;
}
