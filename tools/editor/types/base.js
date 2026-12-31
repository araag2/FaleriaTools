import {CONDITIONS, DAMAGE_TYPES} from "./options.js";
import {CUSTOM, FormError, blocks, clone, entries, field, hasOnly, isObject, list, setKey, text} from "../fields.js";
import {entriesToText, textToEntries} from "../../shared/text.js";
import {armorCategoryOf, isToolKind, isWeaponKind} from "../../../characters/model/item-kinds.js";

/**
 * Headings of a form. `isFolded` ones start closed, unless they hold something. `isShown(values)` hides one that isn't of use,
 * `layout` names another way to draw it (see drawForm in widgets.js).
 */
export const section = (title, fields, opts = {}) => ({title, fields, ...opts});

export const nameField = field("name", "Name", text, {
	isWide: true,
	write: (out, val, orig) => {
		if (!val.trim() && orig.name) throw new FormError("The name can't be empty.");
		setKey(out, "name", val.trim());
	},
});

/** The custom books' entries of a type as options for a list: `toValue(row)` is what to store for one. */
export const ownOptions = (prop, toValue) => database => database.getOwnRows().filter(it => it.type.prop === prop).map(row => [toValue(row), `${row.name} (${row.source})`]);

/** The weapons and tools of the custom books that a character can be proficient with. `toValue(row, name)` is what to store, "bear claw|fbg" if left out. */
const ownKinds = isLike => (toValue = (row, name) => `${name}|${row.source}`.toLowerCase()) => database => database.getOwnRows()
	.filter(({type, ent}) => ["item", "baseitem"].includes(type.prop) && isLike(ent))
	.map(row => [toValue(row, row.ent.name), `${row.ent.name} (${row.source})`]);
export const ownWeapons = ownKinds(isWeaponKind);
export const ownTools = ownKinds(isToolKind);
/** The categories of armor that the custom books use, as options: ["woven", "Woven"] */
export const ownArmorCategories = database => [...new Set(database.getOwnRows().map(it => armorCategoryOf(it.ent)).filter(Boolean))].sort().map(it => [it, it.replace(/^./, first => first.toUpperCase())]);

/** Types of damage, or conditions, such as those that something is immune to. */
export const damageList = (id, label) => field(id, label, list(DAMAGE_TYPES), {symbols: "damage", isWide: true});
export const conditionList = (id, label) => field(id, label, list(CONDITIONS), {
	symbols: "condition",
	isWide: true,
	moreOptions: database => ownOptions("condition", ({ent}) => ent.name.toLowerCase())(database).filter(([own]) => !CONDITIONS.some(([it]) => it === own)),
});

export const description = (label = "Description", opts = {}) => field("entries", label, entries, opts);

// Entries that end with blocks that have a name, after some text. Each of the two is a field.
const isNamed = it => isObject(it) && typeof it.name === "string" && Array.isArray(it.entries);
const splitEntries = (list = []) => {
	if (!Array.isArray(list)) return [list, []];
	const at = list.findLastIndex(it => !isNamed(it)) + 1;
	return [list.slice(0, at), list.slice(at)];
};
const joinEntries = (out, text, named, orig) => {
	const all = [...text, ...named];
	if (all.length || orig.entries?.length === 0) out.entries = all;
	else delete out.entries;
};

/** An introduction, and named blocks such as a race's traits. `one` is what a block is called. */
export const introField = (label, opts = {}) => ({
	...description(label, opts),
	id: "intro",
	keys: ["entries"],
	read: ent => entriesToText(splitEntries(ent.entries ?? [])[0]) ?? CUSTOM,
	write: (out, val, orig) => joinEntries(out, textToEntries(val), splitEntries(out.entries)[1], orig),
});
export const namedBlocks = (label, one, opts = {}) => ({
	...blocks("traits", label, opts),
	keys: ["entries"],
	newBlock: () => ({type: "entries", name: `New ${one}`, entries: [`Describe the ${one}.`]}),
	read: ent => clone(splitEntries(ent.entries)[1]),
	write: (out, val, orig) => {
		// Everything before the old blocks is the introduction, which can have got headings of its own
		const all = out.entries ?? [];
		joinEntries(out, all.slice(0, all.length - splitEntries(orig.entries)[1].length), clone(val), orig);
	},
});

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
 * A way to narrow down the list, such as spells by level: `read(ent)` gives one value, or a list of them. `options` are [value, label] pairs,
 * in the order to offer them; other values are their own label. With `path`, `read` also gets what is in that file.
 */
export const filter = (label, read, options = [], opts = {}) => ({label, read, options, ...opts});

/**
 * What the editor knows about a type of entry. A type is this, plus whatever it does differently:
 *  prop            its key in a book file
 *  label, plural
 *  files | index   where the official ones are: files in data/, or the index of a folder with a file per book
 *  sections        its form; without one, entries are edited as JSON
 *  template        a new entry (without name and source), or a function (book, database) that gives a promise of one
 *  info(ent)       the small text next to its name in the list; infoLabel says what it is, such as "Pantheon"
 *  filters         the ways to narrow down the list; if left out, by its info
 *  displayName(ent)
 *  canCopy         entries can be based on another one ("_copy")
 *  canLink         the site's text can link to it
 *  listedUnder     the type whose heading it is listed under
 *  isLike(ent)     whether an entry from elsewhere looks like one of these
 *  getSource(ent)  the ID of its book
 *  canHide         entries can be hidden on the site. Its hideKeys are what the site needs to find one, next to the name and book.
 *  hideCategories  what hides all of them in a book; without, they are hidden one by one
 *  followers       the type of the entries that are hidden along with it, because they refer to it
 *  parts           the entries that belong to it, such as a class's features (see features.js)
 *  uniqueKeys      {key: label} of the keys that no other entry of the book may share, if the `scope` keys are the same too
 *  pointers(ent)   [{prop, name, source, move(name, source)}] of the entries it refers to, so that it can follow when those get another name.
 *                  Entries go by their name, or by `idKey`. What it is based on ("_copy") is always one of them.
 *  blockTypes      the types whose named blocks (traits, features...) can be inserted here, if there are others than its own
 *  versions        {getVersions, makeVersion, getOutdated}, see item-versions.js
 *  fluffProp       the type whose lore files it shares, and getFluffName(ent) if it goes by another name there
 *  pGetPreview(ent, database)  the entry to show in the preview, if it isn't itself
 *  getCallNames(ent)  how its text can refer to it, the usual way first
 *  toOwn(ent, source)     see above
 *  pComplete(ent, pRead)  adds what the site keeps in other files to an official entry
 */
export const makeType = type => ({
	info: () => "",
	displayName: ent => String(ent.name || "(unnamed)"),
	canCopy: false,
	canLink: true,
	canHide: true,
	hideKeys: [],
	hideCategories: [type.prop, ...(type.parts ? [type.parts.prop] : [])],
	/** What hides an entry, see config.js. */
	toHideRow: (ent, source) => {
		const row = {category: type.prop, source, name: String(ent.name ?? "")};
		for (const k of type.hideKeys ?? []) if (ent[k] != null) row[k] = ent[k];
		return row;
	},
	filters: type.info ? [filter(type.infoLabel ?? "Kind", type.info)] : [],
	isLike: () => false,
	getSource: ent => ent.source,
	uniqueKeys: {name: "name"},
	scope: [],
	idKey: "name",
	toOwn,
	...type,
	pointers: ent => [
		...(isObject(ent._copy) ? [{prop: type.prop, name: ent._copy.name, source: ent._copy.source, move: (name, source) => Object.assign(ent._copy, {name, source})}] : []),
		...(type.pointers?.(ent) ?? []),
	],
	fields: (type.sections ?? []).flatMap(it => it.fields),
	pCreate: async (book, database) => ({
		name: `New ${type.label.toLowerCase()}`,
		source: book.id,
		...structuredClone(typeof type.template === "function" ? await type.template(book, database) : type.template),
	}),
});
