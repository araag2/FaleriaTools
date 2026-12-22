import {entriesToText, textToEntries} from "./text.js";

/**
 * Fields: what a form shows, and how that maps to an entry's JSON. Nothing here touches the page (see widgets.js).
 *
 * A field is {id, label, widget, read(ent), write(out, value, orig), ...options for its widget}.
 *  - `read` gives the value to show, or CUSTOM if the form can't show what the entry holds. That is then kept as it is.
 *  - `write` puts a changed value into the entry, and throws a FormError if it isn't valid.
 * Values are text (also for numbers), booleans, lists, or an object for a group of inputs that belong together.
 * `keys` are the keys of the entry it uses, if that isn't just its id.
 */

export const CUSTOM = Symbol("custom");

/** A message for the user about something they filled in. */
export class FormError extends Error {}

// ----- Plain JSON helpers -----

export const isObject = val => typeof val === "object" && val !== null && !Array.isArray(val);
export const asList = val => Array.isArray(val) ? val : val == null ? [] : [val];
export const hasOnly = (obj, keys) => Object.keys(obj).every(k => keys.includes(k));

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

const isSameText = (a, b) => a.toLowerCase() === b.toLowerCase();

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
 * `toText` and `fromText` convert values that aren't in the list.
 */
export const combo = (options, {toText = val => typeof val === "string" ? val : null, fromText = txt => txt} = {}) => ({
	widget: "combo",
	options,
	blank: "",
	read: val => val == null ? "" : options.find(([v]) => isSame(v, val))?.[1] ?? toText(val) ?? CUSTOM,
	write: txt => {
		txt = txt.trim();
		return txt ? clone(options.find(([, label]) => isSameText(label, txt))?.[0]) ?? fromText(txt) : undefined;
	},
});

/** A list of values, shown as chips. `options` are the suggestions: texts, or [value, label] pairs. Values that aren't text are shown and kept. */
export const list = (options = []) => ({
	widget: "list",
	options: options.map(it => Array.isArray(it) ? it : [it, it]),
	blank: [],
	read: val => val == null ? [] : Array.isArray(val) ? clone(val) : CUSTOM,
	write: val => clone(val),
});

/** A dropdown over [value, label] pairs. */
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
	write: (out, val) => setKey(out, id, codec.write(val, label)),
	...opts,
});

/**
 * Several inputs that are stored together. `parts` are {id, label, widget, options...}; the field's value is {partId: value}.
 * `read` and `write` are the field's own. The group's label is only drawn with `isLabelled`: usually its parts say enough.
 */
export const group = (id, label, parts, {read, write, ...opts}) => ({
	id,
	label,
	widget: "group",
	parts,
	blank: Object.fromEntries(parts.map(part => [part.id, part.blank ?? ""])),
	read,
	write,
	...opts,
});

/** An input inside a group. */
export const part = (id, label, codec, opts = {}) => ({id, label, widget: codec.widget, options: codec.options, blank: codec.blank, ...opts});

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
		for (const it of this.fields) {
			const val = this.values[it.id];
			if (val === CUSTOM || (!isWriteAll && isSame(val, this.loaded[it.id]))) continue;
			it.write(out, val, this.orig);
		}
		if (!out.name && this.values.name !== CUSTOM) throw new FormError("The name can't be empty.");
		// A key that was stored as null stays so
		for (const [k, v] of Object.entries(this.orig)) if (v === null && !(k in out)) out[k] = null;
		return out;
	}

	/** The edited entry, with everything that some fields hold taken from another entry. */
	dumpWith (fields, other) {
		const out = this.dump();
		for (const k of keysOf(fields)) setKey(out, k, clone(other[k]));
		return out;
	}
}
