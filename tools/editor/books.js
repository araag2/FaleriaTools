import * as defaultStore from "./store.js";
import {FormError, clone} from "./fields.js";
import {getBase} from "./copies.js";
import {getType} from "./types/index.js";

/** The custom books in homebrew/ and every change to their entries. Nothing here touches the page. */

const FOLDER = "homebrew/";
const isSameText = (a, b) => String(a ?? "").toLowerCase() === String(b ?? "").toLowerCase();

export class Book {
	constructor (path, {data, version}) {
		const [source] = data?._meta?.sources ?? [];
		if (!source?.json) throw new Error(`${path} isn't a book file (it has no "_meta.sources").`);
		Object.assign(this, {path, data, version});
	}

	get source () { return this.data._meta.sources[0]; }
	get id () { return this.source.json; }
	get name () { return this.source.full ?? this.id; }
	get color () { return this.source.color ? `#${this.source.color}` : null; }

	/** The types of entry in this book. */
	get props () { return Object.keys(this.data).filter(k => !k.startsWith("_") && Array.isArray(this.data[k]) && this.data[k].length); }

	/** The position of an entry by name, or -1. `except` is the position of an entry to leave out. */
	find (prop, name, except = -1) {
		return (this.data[prop] ?? []).findIndex((ent, i) => i !== except && isSameText(ent.name, name) && isSameText(ent.source ?? this.id, this.id));
	}

	/** `name`, or "name 2", "name 3"... if that is taken. */
	uniqueName (prop, name) {
		for (let i = 1; ; i++) {
			const out = i > 1 ? `${name} ${i}` : name;
			if (this.find(prop, out) < 0) return out;
		}
	}
}

/**
 * The site only builds entries based on another one if the book lists the base's book: `_meta.dependencies` for other books,
 * `_meta.internalCopies` for this one. Adds what is missing.
 */
function updateCopyMeta (id, data) {
	for (const prop of Object.keys(data).filter(k => getType(k).canCopy)) {
		const sources = [...new Set(data[prop].map(ent => getBase(ent)?.source).filter(Boolean))].sort();
		if (sources.some(it => isSameText(it, id))) {
			const list = data._meta.internalCopies ??= [];
			if (!list.includes(prop)) list.push(prop);
		}
		for (const source of sources.filter(it => !isSameText(it, id))) {
			const list = (data._meta.dependencies ??= {})[prop] ??= [];
			if (!list.includes(source)) list.push(source);
		}
	}
}

export class Library {
	constructor (books, {store = defaultStore, now = () => Date.now()} = {}) {
		Object.assign(this, {books, _store: store, _now: now});
	}

	/** Every book the site loads, and what went wrong with the ones that can't be read. */
	static async pLoad (opts = {}) {
		const store = opts.store ?? defaultStore;
		const {data: index} = await store.pLoad(`${FOLDER}index.json`);
		const errors = [];
		const books = await Promise.all((index.toImport ?? []).map(async file => {
			try {
				return new Book(`${FOLDER}${file}`, await store.pLoad(`${FOLDER}${file}`));
			} catch (e) {
				errors.push(e.message);
				return null;
			}
		}));
		return {library: new Library(books.filter(Boolean), opts), errors};
	}

	/** An entry in any book by name and source, or undefined. */
	findEntry (prop, name, source) {
		for (const book of this.books) {
			const ent = (book.data[prop] ?? []).find(it => isSameText(it.name, name) && isSameText(it.source ?? book.id, source));
			if (ent) return ent;
		}
	}

	/** [{book, index, ent}] of the entries in any book that are based on this one. */
	findCopies (prop, name, source) {
		return this.books.flatMap(book => (book.data[prop] ?? [])
			.map((ent, index) => ({book, index, ent}))
			.filter(({ent}) => isSameText(getBase(ent)?.name, name) && isSameText(getBase(ent)?.source, source)));
	}

	/** Change a book: `change` edits a copy of its data, which only counts once it is saved. */
	async pUpdate (book, change) {
		const data = clone(book.data);
		change(data);
		for (const k of Object.keys(data)) if (!k.startsWith("_") && Array.isArray(data[k]) && !data[k].length) delete data[k];
		updateCopyMeta(book.id, data);
		data._meta.dateLastModified = Math.floor(this._now() / 1000);
		book.version = await this._store.pSave(book.path, data, book.version);
		book.data = data;
	}

	/** Read a book again from disk. */
	async pReload (book) {
		Object.assign(book, await this._store.pLoad(book.path));
	}

	// ----- Entries -----

	/** Add an entry, at the end or at `index`, and return its position. */
	async pAdd (book, prop, ent, index = book.data[prop]?.length ?? 0) {
		await this.pUpdate(book, data => (data[prop] ??= []).splice(index, 0, ent));
		return index;
	}

	/**
	 * Save an edited entry. Returns {ent, moved}: the entry as stored, and how many entries based on it now point to its new name.
	 * `pConfirm({title, text, yes})` asks the user; null is returned if they cancel.
	 */
	async pSaveEntry (book, prop, index, ent, pConfirm) {
		const old = book.data[prop][index];
		ent = {...ent, name: String(ent.name ?? "").trim()};
		if (!ent.name) throw new FormError("The entry needs a name.");
		if (!("source" in ent)) ent.source = book.id;
		if (ent.source !== book.id && !await pConfirm({
			title: "Different source",
			text: `This entry's source is "${ent.source}", not this book's ID ("${book.id}"). It won't be listed under this book on the site.`,
			yes: "Save anyway",
		})) return null;
		if (book.find(prop, ent.name, index) >= 0) throw new FormError(`This book already has a ${getType(prop).label.toLowerCase()} named "${ent.name}".`);

		await this.pUpdate(book, data => data[prop][index] = ent);
		const moved = getType(prop).canCopy ? await this._pRenameBase(prop, [old.name, old.source ?? book.id], [ent.name, ent.source]) : 0;
		return {ent, moved};
	}

	/** Point the entries based on a renamed entry at its new name. */
	async _pRenameBase (prop, [oldName, oldSource], [name, source]) {
		if (oldName === name && oldSource === source) return 0;
		const copies = this.findCopies(prop, oldName, oldSource);
		for (const book of new Set(copies.map(it => it.book))) {
			await this.pUpdate(book, data => {
				for (const it of copies.filter(it => it.book === book)) Object.assign(data[prop][it.index]._copy, {name, source});
			});
		}
		return copies.length;
	}

	pDuplicate (book, prop, index) {
		const ent = clone(book.data[prop][index]);
		ent.name = book.uniqueName(prop, `${ent.name} (copy)`);
		return this.pAdd(book, prop, ent, index + 1);
	}

	pRemove (book, prop, index) {
		return this.pUpdate(book, data => data[prop].splice(index, 1));
	}
}
