import {entriesToText, hasOnly, isObject, textToEntries} from "../shared/text.js";

/**
 * Fields: what a form shows, and how that maps to an entry's JSON. Nothing here touches the page (see widgets.js).
 *
 * A field is {id, label, widget, read(ent), write(out, value, orig), ...options for its widget}.
 *  - `read` gives the value to show, or CUSTOM if the form can't show what the entry holds. That is then kept as it is.
 *  - `write` puts a changed value into the entry, and throws a FormError if it isn't valid.
 * Values are text (also for numbers), booleans, lists, or an object for a group of inputs that belong together.
 * `keys` are the keys of the entry it uses, if that isn't just its id.
 * `follows: {id, get(values)}` is for a value that depends on another field: it changes along with that one, and is stored along with it.
 * `isShown(values)` says when a field, or a part of a group, is of use: others are hidden, but keep what they hold.
 */

export const CUSTOM = Symbol("custom");

/** A message for the user about something they filled in. */
export class FormError extends Error {}

// ----- Plain JSON helpers -----

export {hasOnly, isObject};
export const asList = val => Array.isArray(val) ? val : val == null ? [] : [val];
/** Whether two names are the same: the site doesn't look at capitals either. */
export const isSameText = (a, b) => String(a ?? "").toLowerCase() === String(b ?? "").toLowerCase();

export function clone (val) {
	if (Array.isArray(val)) return val.map(clone);
	return isObject(val) ? Object.fromEntries(Object.entries(val).map(([k, v]) => [k, clone(v)])) : val;
}

export function isSame (a, b) {
	if (a === b) return true;
	if (Array.isArray(a)) return Array.isArray(b) && a.length === b.length && a.every((v, i) => isSame(v, b[i]));
	if (!isObject(a) || !isObject(b)) return false;
	const keys = Object.keys(a);
	return keys.length === Object.keys(b).length && keys.every(k => k in b && isSame(a[k], b[k]));
}

const isEmpty = val => val == null || val === "" || (typeof val === "object" && !Object.keys(val).length);

/** Set a key, or remove it if there is nothing to store. */
export function setKey (out, key, val) {
	if (isEmpty(val)) delete out[key];
	else out[key] = val;
}

// ----- Codecs: one JSON value <-> one input -----

export function parseNumber (text, label, {isRequired = false, isInteger = false} = {}) {
	text = text.trim();
	if (!text) {
		if (isRequired) throw new FormError(`"${label}" is required.`);
		return undefined;
	}
	if (!(isInteger ? /^[+-]?\d+$/ : /^[+-]?(\d+\.?\d*|\.\d+)$/).test(text)) throw new FormError(`"${label}" must be a ${isInteger ? "whole " : ""}number (got "${text}").`);
	return Number(text);
}

export const text = {
	widget: "text",
	blank: "",
	read: val => val == null ? "" : typeof val === "string" ? val : CUSTOM,
	write: val => val.trim(),
};

const makeNumber = opts => ({
	widget: "number",
	blank: "",
	read: val => val == null ? "" : typeof val === "number" ? String(val) : CUSTOM,
	write: (val, label) => parseNumber(val, label, opts),
});
export const number = makeNumber();
export const integer = makeNumber({isInteger: true});

/**
 * Text with suggestions, where anything else can be typed too. `options` are [value, label] pairs; the form holds the label.
 * `toText` and `fromText` convert values that aren't in the list. With `isStrict` only what is in the list can be entered.
 */
export const combo = (options, {toText = val => typeof val === "string" ? val : null, fromText = txt => txt, isStrict = false} = {}) => ({
	widget: "combo",
	options,
	blank: "",
	read: val => val == null ? "" : options.find(([v]) => isSame(v, val))?.[1] ?? (isStrict ? null : toText(val)) ?? CUSTOM,
	write: (txt, label) => {
		txt = txt.trim();
		if (!txt) return undefined;
		const found = options.find(([, it]) => isSameText(it, txt));
		if (!found && isStrict) throw new FormError(`"${label}": pick one from the list (got "${txt}").`);
		return found ? clone(found[0]) : fromText(txt);
	},
});

/** Texts as options for a dropdown. */
export const same = list => list.map(it => [it, it]);

/**
 * A list of values, shown as chips. `options` are the suggestions: texts, or [value, label] pairs. Values that aren't text are shown and kept.
 * Its field can also have `describe(value)`, the text for one that isn't an option, and `moreOptions(database)`, those that the custom books add.
 * Where the site can't do anything with text of your own, `mustPick` says how to add something: only options and references ("name|book") can be entered.
 */
export const list = (options = [], {mustPick = null} = {}) => ({
	widget: "list",
	options: options.map(it => Array.isArray(it) ? it : [it, it]),
	blank: [],
	read: val => val == null ? [] : Array.isArray(val) ? clone(val) : CUSTOM,
	write: (val, label, old) => {
		const wrong = mustPick && val.find(it => typeof it === "string" && !it.includes("|") && !options.some(([v]) => v === it) && !old?.includes(it));
		if (wrong) throw new FormError(`${label}: there is no "${wrong}". ${mustPick}`);
		return clone(val);
	},
});

/** A dropdown over [value, label] pairs, or [value, label, heading]. */
export const choice = options => ({
	widget: "choice",
	options,
	blank: options[0][0],
	read: val => options.some(([v]) => isSame(v, val ?? null)) ? val ?? null : CUSTOM,
	write: val => clone(val),
});

export const entries = {
	widget: "entries",
	blank: "",
	read: val => entriesToText(val) ?? CUSTOM,
	write: textToEntries,
};

// ----- Fields -----

/** One JSON key, shown by one input. */
export const field = (id, label, codec, opts = {}) => ({
	id,
	label,
	widget: codec.widget,
	options: codec.options,
	blank: codec.blank,
	read: ent => codec.read(ent[id]),
	write: (out, val, orig) => setKey(out, id, codec.write(val, label, orig?.[id])),
	...opts,
});

/**
 * Several inputs that are stored together. `parts` are {id, label, widget, options...}; the field's value is {partId: value}.
 * `read` and `write` are the field's own. A group's label is only drawn with `isLabelled`: usually its parts say enough.
 */
export const group = (id, label, parts, {read, write, ...opts}) => ({
	id,
	label,
	widget: "group",
	parts,
	blank: Object.fromEntries(parts.map(it => [it.id, it.blank === undefined ? "" : it.blank])),
	read,
	write,
	...opts,
});

/** An input inside a group. */
export const part = (id, label, codec, opts = {}) => ({id, label, widget: codec.widget, options: codec.options, blank: codec.blank, ...opts});

/** A switch for a key that is true, or missing. */
export const flag = (id, label, opts = {}) => ({
	id,
	label,
	widget: "check",
	blank: false,
	read: ent => !!ent[id],
	write: (out, val, orig) => {
		if (val) out[id] = orig[id] || true;
		else if (orig[id] !== false) delete out[id];
	},
	...opts,
});

/**
 * Another entry that this one belongs to, such as a subclass's class. Its value is {name, source}, stored under two keys.
 * `prop` is the type to pick from.
 */
export const reference = (id, label, prop, [nameKey, sourceKey], opts = {}) => ({
	id,
	label,
	widget: "reference",
	prop,
	keys: [nameKey, sourceKey],
	blank: {name: "", source: ""},
	read: ent => ({name: ent[nameKey] ?? "", source: ent[sourceKey] ?? ""}),
	write: (out, {name, source}, orig) => {
		if (!name && !orig[nameKey]) return;
		if (!name) throw new FormError(`Pick the ${label.toLowerCase()} this belongs to.`);
		Object.assign(out, {[nameKey]: name, [sourceKey]: source});
	},
	...opts,
});

/** A list of named blocks of text, such as a creature's actions. Its value is the list itself. */
export const blocks = (id, label, opts = {}) => ({
	id,
	label,
	widget: "blocks",
	blank: [],
	read: ent => ent[id] == null ? [] : Array.isArray(ent[id]) && ent[id].every(isObject) ? clone(ent[id]) : CUSTOM,
	write: (out, val, orig) => {
		if (val.length || orig[id] != null) out[id] = clone(val);
		else delete out[id];
	},
	...opts,
});

// Changes to one block. An input the block can't show (`null`) isn't written, and an empty one doesn't add a key.
export const newBlock = () => ({name: "New feature", entries: ["Description."]});
export const blockName = block => block.name == null ? "" : typeof block.name === "string" ? block.name : null;
export const blockText = block => entriesToText(block.entries);
export const setBlockName = (block, name) => { if (name.trim() || "name" in block) block.name = name.trim(); };
export const setBlockText = (block, txt) => {
	const val = textToEntries(txt);
	if (val.length || "entries" in block) block.entries = val;
};

// ----- Form -----

export const keysOf = fields => [...new Set(fields.flatMap(it => it.keys ?? [it.id]))];

/** An entry being edited: its values by field id. Only changed values are written back, so nothing else can change. */
export class Form {
	constructor (fields, ent) {
		this.fields = fields;
		this.orig = clone(ent);
		this.loaded = Object.fromEntries(fields.map(it => [it.id, it.read(ent)]));
		this.values = clone(this.loaded);
	}

	/** The edited entry. `isWriteAll` also writes unchanged values, to test that this makes no difference. */
	dump ({isWriteAll = false} = {}) {
		const out = clone(this.orig);
		const isChanged = id => !isSame(this.values[id], this.loaded[id]);
		for (const it of this.fields) {
			const val = this.values[it.id];
			if (val === CUSTOM || !(isWriteAll || isChanged(it.id) || (it.follows && isChanged(it.follows.id)))) continue;
			it.write(out, val, this.orig);
		}
		// A key that was stored as null stays so
		for (const [k, v] of Object.entries(this.orig)) if (v === null && !(k in out)) out[k] = null;
		return out;
	}

	/** Go on from the entry as it was stored, which is what `values` stand for from now on. */
	rebase (ent, values) {
		this.orig = clone(ent);
		this.loaded = clone(values);
	}

	/** The edited entry, with everything that some fields hold taken from another entry. */
	dumpWith (fields, other) {
		const out = this.dump();
		for (const k of keysOf(fields)) setKey(out, k, clone(other[k]));
		return out;
	}
}
