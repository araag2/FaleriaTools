import * as defaultStore from "./store.js";
import {SharedFile} from "./shared-file.js";
import {getType} from "./types/index.js";

/** What the site hides, and how it shows its books: faleria-config.json. The site applies it with js/faleria.js. Nothing here touches the page. */

const PATH = "faleria-config.json";
const lower = val => String(val).toLowerCase();

/** What tells the rows of "disabledEntries" apart. */
const keyOfRow = row => lower(Object.keys(row).sort().map(k => `${k}=${row[k]}`).join("|"));
const placeOfRow = ({category, source}) => lower(`${category}|${source}`);

/** The lists in the file: what tells their items apart, and what they are sorted by. */
const LISTS = {
	disabledSources: {keyOf: lower, rankOf: lower},
	faleriaSources: {keyOf: lower, rankOf: lower},
	disabledEntries: {keyOf: keyOfRow, rankOf: row => lower([row.source, row.category, row.name ?? "", keyOfRow(row)].join("\0"))},
};
const compare = (a, b) => a < b ? -1 : a > b ? 1 : 0;

/** The rows that hide an entry: its own, and those of its features. */
export function getHideRows (type, ent, source) {
	if (!type.canHide) return [];
	return [type.toHideRow(ent, source), ...(ent._features ?? []).map(it => getType(type.parts.prop).toHideRow(it, it.source ?? source))];
}

export class SiteConfig {
	constructor (store = defaultStore) {
		this._file = new SharedFile(PATH, store);
		this._index();
	}

	async pLoad () {
		await this._file.pLoad();
		this._index();
	}

	_index () {
		const {disabledSources = [], faleriaSources = [], disabledEntries = []} = this._file.data;
		this._books = new Set(disabledSources.map(lower));
		this._tagged = new Set(faleriaSources.map(lower));
		this._rows = new Set(disabledEntries.map(keyOfRow));
		this._places = new Set(disabledEntries.map(placeOfRow)); // most entries are in none of these, which saves making their row's key
	}

	async _pUpdate (change) {
		await this._file.pUpdate(change);
		this._index();
	}

	// ----- What is hidden -----

	isBookHidden (id) { return this._books.has(lower(id)); }

	isRowHidden (row) { return this._places.has(placeOfRow(row)) && this._rows.has(keyOfRow(row)); }

	/** Why the site doesn't show an entry: because the whole "book" or "section" is hidden, or just this "entry". Null if the site shows it. */
	whyHidden (type, ent, source) {
		if (this.isBookHidden(source)) return "book";
		if (!type.canHide) return null;
		const row = type.toHideRow(ent, source);
		if (!this._places.has(placeOfRow(row))) return null;
		return this.isRowHidden({category: row.category, source}) ? "section" : this.isRowHidden(row) ? "entry" : null;
	}

	/** Add things to the lists of the file, and remove others: {add: {disabledSources: ["XGE"]}, remove: {...}}. Gives the change that undoes it. */
	async pChange ({add = {}, remove = {}}) {
		const undo = {add: {}, remove: {}};
		await this._pUpdate(data => {
			for (const [id, {keyOf, rankOf}] of Object.entries(LISTS)) {
				if (!add[id]?.length && !remove[id]?.length) continue;
				const before = new Map((data[id] ?? []).map(it => [keyOf(it), it]));
				const after = new Map(before);
				for (const it of remove[id] ?? []) after.delete(keyOf(it));
				for (const it of add[id] ?? []) after.set(keyOf(it), it);
				undo.add[id] = [...before].filter(([key]) => !after.has(key)).map(([, it]) => it);
				undo.remove[id] = [...after].filter(([key]) => !before.has(key)).map(([, it]) => it);
				data[id] = [...after.values()].map(it => [rankOf(it), it]).sort(([a], [b]) => compare(a, b)).map(([, it]) => it);
			}
		});
		return undo;
	}

	pSetBooks (ids, isHidden) {
		return this.pChange({[isHidden ? "add" : "remove"]: {disabledSources: ids}});
	}

	/** Hide or show entries. `rows` hide them, see `getHideRows`. */
	pSetEntries (rows, isHidden) {
		return this.pChange({[isHidden ? "add" : "remove"]: {disabledEntries: rows}});
	}

	/** Hide or show everything of some types in a book, also what is added later. `rows` would hide those entries one by one. */
	pSetSection (types, source, rows, isHidden) {
		const sections = types.filter(it => it.canHide).flatMap(it => it.hideCategories).map(category => ({category, source}));
		if (!isHidden) return this.pChange({remove: {disabledEntries: [...sections, ...rows]}});
		if (!sections.length) return this.pSetEntries(rows, true); // the site has no section for them
		const places = new Set(sections.map(placeOfRow));
		return this.pChange({add: {disabledEntries: sections}, remove: {disabledEntries: rows.filter(it => places.has(placeOfRow(it)))}});
	}

	/** After entries got another name or were deleted: what was hidden stays hidden. Each change is {before, after}, the rows of an entry then and now. */
	pFollow (changes) {
		const hidden = changes.filter(({before: [row]}) => row && this.isRowHidden(row));
		return this.pChange({remove: {disabledEntries: hidden.flatMap(it => it.before)}, add: {disabledEntries: hidden.flatMap(it => it.after)}});
	}

	// ----- Books -----

	/** Whether a book is in the "Faleria" group of the site's source filter. */
	isTagged (id) { return this._tagged.has(lower(id)); }

	pSetTagged (id, isTagged) {
		return this.pChange({[isTagged ? "add" : "remove"]: {faleriaSources: [id]}});
	}

	/** The colors that replace those of official books, by ID. Custom books have theirs in their own file. */
	get colors () { return this._file.data.sourceColors ?? {}; }

	pSetColor (id, color) {
		return this._pUpdate(data => {
			const {[id]: _, ...colors} = data.sourceColors ?? {};
			if (color) colors[id] = color;
			const all = Object.entries(colors).sort(([a], [b]) => compare(lower(a), lower(b)));
			if (all.length) data.sourceColors = Object.fromEntries(all);
			else delete data.sourceColors;
		});
	}

	/** Forget a book that is deleted. */
	pForget (id) {
		return this._pUpdate(data => {
			for (const key of ["disabledSources", "faleriaSources"]) if (data[key]) data[key] = data[key].filter(it => lower(it) !== lower(id));
			if (data.disabledEntries) data.disabledEntries = data.disabledEntries.filter(it => lower(it.source) !== lower(id));
		});
	}
}
