import * as defaultStore from "./store.js";
import {ChangedOnDiskError} from "./store.js";
import {FormError, clone, isSameText, setKey} from "./fields.js";
import {SharedFile} from "./shared-file.js";
import {SiteConfig, getHideRows} from "./config.js";
import {allTypes, getOwnerType, getType} from "./types/index.js";
import {getBase} from "./copies.js";

/** The custom books in homebrew/ and every change to them and their entries. Nothing here touches the page. */

const FOLDER = "homebrew/";
const ID_PATTERN = /^[A-Za-z][A-Za-z0-9_-]{1,19}$/;

/**
 * The entries of a type as the editor shows them: [{ent, index}], where `index` is the position in the file.
 * A class has its features with it. Features are only listed by themselves if their class isn't in the book.
 */
export function getEntries (data, id, {prop, parts}) {
	const ents = data[prop] ?? [];
	const owner = getOwnerType(prop);
	if (parts) return parts.join(ents, data[parts.prop] ?? [], id).map((ent, index) => ({ent, index}));
	const all = ents.map((ent, index) => ({ent, index}));
	if (!owner) return all;
	const owners = data[owner.prop] ?? [];
	return all.filter(({ent}) => !owners.some(it => owner.parts.isOwner(it, ent, id)));
}

/** Put an entry in a book's data, with its features where the site wants them. It replaces the one at `index`, or goes before it if it `isNew`. */
function putEntry (data, id, {prop, parts}, index, ent, isNew = false) {
	const list = data[prop] ??= [];
	if (parts) {
		const {main, features} = parts.split(ent, id, isNew ? ent : list[index]);
		if (features) {
			const owners = isNew ? [main] : [list[index], main];
			data[parts.prop] = [...(data[parts.prop] ?? []).filter(it => !owners.some(owner => parts.isOwner(owner, it, id))), ...features];
		}
		ent = main;
	}
	list.splice(index, isNew ? 0 : 1, ent);
}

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

	/** [{ent, index}] of a type, see above. */
	getEntries (type) { return getEntries(this.data, this.id, type); }

	getEntry (type, index) { return this.getEntries(type).find(it => it.index === index)?.ent; }

	/**
	 * The position of the entry with the same name as `ent` (or the same `key`), or -1. Subraces also need the same race, and so on (`scope`).
	 * `except` is the position of an entry to leave out.
	 */
	find (prop, ent, except = -1, key = "name") {
		const keys = [key, ...getType(prop).scope];
		return (this.data[prop] ?? []).findIndex((it, i) => i !== except && isSameText(it.source ?? this.id, this.id) && keys.every(k => isSameText(it[k], ent[k])));
	}

	/** The position of the entry that an entry from elsewhere has a name in common with, or -1. */
	findClash ({prop, uniqueKeys}, ent) {
		return Object.keys(uniqueKeys).filter(key => key === "name" || ent[key]).map(key => this.find(prop, ent, -1, key)).find(it => it >= 0) ?? -1;
	}

	/** The entry with a name that isn't taken: "name", or "name 2", "name 3"... */
	withUniqueName (prop, ent) {
		const out = {...ent};
		for (const key of Object.keys(getType(prop).uniqueKeys)) {
			for (let i = 2; out[key] && this.find(prop, out, -1, key) >= 0; i++) out[key] = `${ent[key]}${key === "abbreviation" ? "" : " "}${i}`;
		}
		return out;
	}
}

/** [{type, index, ent, pointers}] of the entries that refer to one, and where they do. */
function findUsers (data, id, {prop, idKey}, {[idKey]: name, source}) {
	return allTypes().flatMap(type => getEntries(data, id, type).map(({ent, index}) => ({
		id,
		type,
		index,
		ent,
		pointers: type.pointers(ent).filter(it => it.prop === prop && isSameText(it.name, name) && isSameText(it.source, source)),
	}))).filter(it => it.pointers.length);
}

/**
 * The site only builds entries based on another one if the book lists the base's book: `_meta.dependencies` for other books,
 * `_meta.internalCopies` for this one. Adds what is missing.
 */
function updateCopyMeta (id, data) {
	for (const prop of Object.keys(data).filter(k => !k.startsWith("_") && Array.isArray(data[k]))) {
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

/** What a book's file says about the book. Colors are stored without "#". */
function makeSource (old, {full, abbreviation, authors = [], version, url, color}) {
	const out = {...old, abbreviation: abbreviation || old.json, full, version: version || "1.0.0"};
	setKey(out, "authors", authors);
	setKey(out, "url", url);
	setKey(out, "color", color?.replace("#", ""));
	return out;
}

export class Library {
	/** `config` is what the site hides, see config.js. */
	constructor (books, index, config, {store = defaultStore, now = () => Date.now()} = {}) {
		Object.assign(this, {books, config, _index: index, _store: store, _now: now});
	}

	/** Every book the site loads, and what went wrong with the ones that can't be read. */
	static async pLoad (opts = {}) {
		const store = opts.store ?? defaultStore;
		const errors = [];
		const [index, config] = [new SharedFile(`${FOLDER}index.json`, store), new SiteConfig(store)];
		await Promise.all([index.pLoad(), config.pLoad().catch(e => errors.push(e.message))]);
		const books = await Promise.all((index.data.toImport ?? []).map(async file => {
			try {
				return new Book(`${FOLDER}${file}`, await store.pLoad(`${FOLDER}${file}`));
			} catch (e) {
				errors.push(e.message);
				return null;
			}
		}));
		return {library: new Library(books.filter(Boolean), index, config, opts), errors};
	}

	getBook (id) { return this.books.find(it => isSameText(it.id, id)); }

	/** An entry in any book by name and source, or undefined. */
	findEntry (prop, name, source) {
		for (const book of this.books) {
			const index = (book.data[prop] ?? []).findIndex(it => isSameText(it.name, name) && isSameText(it.source ?? book.id, source));
			if (index >= 0) return book.getEntry(getType(prop), index);
		}
	}

	/** The entries of any book that refer to this one: creatures based on it, the subclasses of a class, and so on. */
	findUsers (type, ent) {
		return this.books.flatMap(book => findUsers(book.data, book.id, type, ent));
	}

	/** Change a book: `change` edits a copy of its data, which only counts once it is saved. */
	async pUpdate (book, change) {
		const data = clone(book.data);
		change(data);
		for (const k of Object.keys(data)) if (!k.startsWith("_") && Array.isArray(data[k]) && !data[k].length) delete data[k];
		updateCopyMeta(book.id, data);
		data._meta.dateLastModified = this._seconds;
		book.version = await this._store.pSave(book.path, data, book.version);
		book.data = data;
	}

	/** Read a book again from disk. */
	async pReload (book) {
		Object.assign(book, await this._store.pLoad(book.path));
	}

	get _seconds () { return Math.floor(this._now() / 1000); }

	// ----- Books -----

	/** Why a new book can't have this ID, or "". `officialIds` are taken too. */
	checkId (id, officialIds) {
		if (!ID_PATTERN.test(id)) return "The ID must be 2 to 20 letters, digits, - or _, without spaces, and start with a letter.";
		return this.getBook(id) || officialIds.some(it => isSameText(it, id)) ? `Another book already has the ID "${id}".` : "";
	}

	/** Make a new book that the site loads. `details` are {full, abbreviation, authors, version, url, color}. */
	async pCreate (id, details) {
		const file = `${id}.json`;
		const data = {_meta: {sources: [makeSource({json: id}, details)], dateAdded: this._seconds, dateLastModified: this._seconds, edition: "classic"}};
		const version = await this._store.pSave(`${FOLDER}${file}`, data).catch(e => {
			throw e instanceof ChangedOnDiskError ? new FormError(`The file ${FOLDER}${file} already exists.`) : e;
		});
		await this._index.pUpdate(index => { index.toImport = [...(index.toImport ?? []), file]; });
		const book = new Book(`${FOLDER}${file}`, {data, version});
		this.books.push(book);
		return book;
	}

	pSetDetails (book, details) {
		return this.pUpdate(book, data => { data._meta.sources[0] = makeSource(data._meta.sources[0], details); });
	}

	pSetColor (book, color) {
		return this.pUpdate(book, data => setKey(data._meta.sources[0], "color", color?.slice(1)));
	}

	/** Delete a book with everything in it. */
	async pDelete (book) {
		await this._index.pUpdate(index => { index.toImport = index.toImport.filter(it => `${FOLDER}${it}` !== book.path); });
		await this._store.pDelete(book.path, book.version);
		this.books.splice(this.books.indexOf(book), 1);
		await this.config.pForget(book.id);
	}

	/** The entries of other books that refer to one in this book. */
	findDependents (book) {
		return this.books.filter(it => it !== book).flatMap(it => allTypes().flatMap(type => it.getEntries(type).filter(({ent}) => type.pointers(ent).some(({source}) => isSameText(source, book.id))).map(({ent}) => ({book: it, type, ent}))));
	}

	/**
	 * Add many entries at once. `onClash` says what to do with those the book already has by name: "replace", "skip" or "rename".
	 * Gives how many were {added, replaced, skipped}, and the `index` of the last one that came in, or null.
	 */
	async pImport (book, entries, onClash) {
		let result;
		await this.pUpdate(book, data => {
			result = {added: 0, replaced: 0, skipped: 0, index: null};
			const draft = new Book(book.path, {data});
			for (const {type, ent} of entries) {
				const at = draft.findClash(type, ent);
				if (at >= 0 && onClash === "skip") result.skipped++;
				else if (at >= 0 && onClash === "replace") {
					putEntry(data, book.id, type, at, ent);
					Object.assign(result, {replaced: result.replaced + 1, index: at});
				} else {
					const index = data[type.prop]?.length ?? 0;
					putEntry(data, book.id, type, index, at < 0 ? ent : draft.withUniqueName(type.prop, ent), true);
					Object.assign(result, {added: result.added + 1, index});
				}
			}
		});
		return result;
	}

	// ----- Entries -----

	/** Add an entry, at the end or at `index`, and return its position. */
	async pAdd (book, prop, ent, index = book.data[prop]?.length ?? 0) {
		await this.pUpdate(book, data => putEntry(data, book.id, getType(prop), index, ent, true));
		return index;
	}

	/**
	 * Save an edited entry. Returns {ent, moved}: the entry as it is now, and how many others were changed to follow its new name.
	 * `pConfirm({title, text, yes})` asks the user; null is returned if they cancel.
	 */
	async pSaveEntry (book, prop, index, ent, pConfirm) {
		const type = getType(prop);
		const old = book.data[prop][index];
		ent = {...ent};
		if ("name" in ent) ent.name = String(ent.name ?? "").trim();
		if (!ent.name && old.name) throw new FormError("The entry needs a name."); // some subraces have none
		if (!("source" in ent)) ent.source = book.id;
		if (ent.source !== book.id && !await pConfirm({
			title: "Different source",
			text: `This entry's source is "${ent.source}", not this book's ID ("${book.id}"). It won't be listed under this book on the site.`,
			yes: "Save anyway",
		})) return null;
		for (const [key, label] of Object.entries(type.uniqueKeys)) {
			if ((ent[key] || key === "name") && book.find(prop, ent, index, key) >= 0) throw new FormError(`This book already has ${/^[aeio]/i.test(type.label) ? "an" : "a"} ${type.label.toLowerCase()} with the ${label} "${ent[key] ?? ""}".`);
		}

		const getRows = (it, {type, index}) => {
			const ent = it.getEntry(type, index);
			return getHideRows(type, ent, ent.source ?? it.id);
		};
		const {idKey} = type;
		const isMoved = (old[idKey] ?? "") !== (ent[idKey] ?? "") || (old.source ?? book.id) !== ent.source;
		const users = isMoved ? this.findUsers(type, {...old, source: old.source ?? book.id}) : [];
		const changed = [{book, type, index}, ...users.map(it => ({book: this.getBook(it.id), type: it.type, index: it.index}))].map(it => ({...it, before: getRows(it.book, it)}));
		for (const it of new Set(changed.map(it => it.book))) {
			await this.pUpdate(it, data => {
				if (it === book) putEntry(data, book.id, type, index, ent);
				if (!isMoved) return;
				for (const user of findUsers(data, it.id, type, {...old, source: old.source ?? book.id})) {
					user.pointers.forEach(pointer => pointer.move(ent[idKey], ent.source));
					putEntry(data, it.id, user.type, user.index, user.ent);
				}
			});
		}
		await this.config.pFollow(changed.map(it => ({before: it.before, after: getRows(it.book, it)})));
		return {ent: book.getEntry(type, index), moved: users.length};
	}

	pDuplicate (book, prop, index) {
		const type = getType(prop);
		const ent = clone(book.getEntry(type, index));
		// A second key that is the same as the name, such as a subclass's short name, stays so
		for (const key of Object.keys(type.uniqueKeys).reverse()) if (key !== "abbreviation" && ent[key]) ent[key] = `${ent[key]} (copy)`;
		return this.pAdd(book, prop, book.withUniqueName(prop, ent), index + 1);
	}

	async pRemove (book, prop, index) {
		const type = getType(prop);
		const {parts} = type;
		const removed = book.getEntry(type, index);
		await this.pUpdate(book, data => {
			const [ent] = data[prop].splice(index, 1);
			if (parts && data[parts.prop]) data[parts.prop] = data[parts.prop].filter(it => !parts.isOwner(ent, it, book.id));
		});
		await this.config.pFollow([{before: getHideRows(type, removed, removed.source ?? book.id), after: []}]);
	}
}
