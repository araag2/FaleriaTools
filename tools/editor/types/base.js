import {CUSTOM, entries, field, hasOnly, isObject, setKey, text} from "../fields.js";
import {textToEntries} from "../text.js";

/** Headings of a form. `isFolded` ones start closed, unless they hold something. */
export const section = (title, fields, opts = {}) => ({title, fields, ...opts});

export const nameField = field("name", "Name", text, {isWide: true});

// The site shows an entry's own "fluff" in its Info and Images tabs. Both fields share that key.
const fluffPart = (id, label, widget, key, {blank, read, write}) => ({
	id,
	label,
	widget,
	blank,
	isWide: true,
	read: ({fluff}) => {
		if (fluff == null) return read(undefined);
		return isObject(fluff) && hasOnly(fluff, ["entries", "images"]) ? read(fluff[key]) : CUSTOM;
	},
	write: (out, val) => {
		const parts = {...out.fluff, [key]: write(val)};
		const fluff = {};
		for (const k of ["entries", "images"]) setKey(fluff, k, parts[k]);
		setKey(out, "fluff", fluff);
	},
});

export const loreSection = section("Lore and pictures", [
	fluffPart("lore", "Lore", "entries", "entries", {
		blank: "",
		read: entries.read,
		write: textToEntries,
	}),
	fluffPart("pictures", "Pictures", "pictures", "images", {
		blank: [],
		read: val => val == null ? [] : Array.isArray(val) ? structuredClone(val) : CUSTOM,
		write: val => structuredClone(val),
	}),
], {isFolded: true, hint: "Shown in the entry's Info and Images tabs."});

/**
 * What the editor knows about a type of entry. A type is this, plus whatever it does differently:
 *  prop          its key in a book file
 *  label, plural
 *  sections      its form; without one, entries are edited as JSON
 *  template      a new entry (without name and source)
 *  info(ent)     the small text next to its name in the list
 *  displayName(ent)
 *  canCopy       entries can be based on another one ("_copy")
 */
export const makeType = type => ({
	info: () => "",
	displayName: ent => String(ent.name || "(unnamed)"),
	canCopy: false,
	...type,
	fields: (type.sections ?? []).flatMap(it => it.fields),
	create: source => ({name: `New ${type.label}`, source, ...structuredClone(type.template)}),
});
