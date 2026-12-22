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
	keys: ["fluff"],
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

// Only the official books use these: page numbers, reprints, and files that go by the entry's name
const OFFICIAL_KEYS = [
	"page", "srd", "srd52", "basicRules", "basicRules2024", "otherSources", "additionalSources", "referenceSources", "reprintedAs", "isReprinted",
	"hasToken", "hasFluff", "hasFluffImages", "soundClip", "altArt", "tokenUrl", "foundryTokenScale",
];

/** An entry, official or not, as one of the book `source`. */
export const toOwn = (ent, source) => ({...Object.fromEntries(Object.entries(ent).filter(([k]) => !OFFICIAL_KEYS.includes(k))), source});

/**
 * What the editor knows about a type of entry. A type is this, plus whatever it does differently:
 *  prop            its key in a book file
 *  label, plural
 *  files | index   where the official ones are: files in data/, or the index of a folder with a file per book
 *  sections        its form; without one, entries are edited as JSON
 *  template        a new entry (without name and source)
 *  info(ent)       the small text next to its name in the list
 *  displayName(ent)
 *  canCopy         entries can be based on another one ("_copy")
 *  canLink         the site's text can link to it
 *  hasParts        other entries belong to it, such as a class's features
 *  fluffProp       the type whose lore files it shares
 *  getCallNames(ent)  how its text can refer to it, the usual way first
 *  toOwn(ent, source)     see above
 *  pComplete(ent, pRead)  adds what the site keeps in other files to an official entry
 */
export const makeType = type => ({
	info: () => "",
	displayName: ent => String(ent.name || "(unnamed)"),
	canCopy: false,
	canLink: true,
	toOwn,
	...type,
	fields: (type.sections ?? []).flatMap(it => it.fields),
	create: source => ({name: `New ${type.label}`, source, ...structuredClone(type.template)}),
});
