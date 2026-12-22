import * as defaultStore from "./store.js";
import {Copies} from "./copies.js";
import {allTypes, getType} from "./types/index.js";

/** Everything the site knows: the custom books, and the official ones in data/, which are only read when they are needed. */

const isSameText = (a, b) => a.toLowerCase() === b.toLowerCase();
const {compare} = new Intl.Collator();
const keyOf = (name, source) => `${name}|${source}`.toLowerCase();

/** What lists show of an entry. `book` and `index` say where a custom one is; official ones have no book. */
function toRow (type, ent, source, book = null, index = -1) {
	const [name, info] = [type.displayName(ent), type.info(ent)];
	return {type, ent, source, book, index, name, info, text: `${name} ${info} ${source}`.toLowerCase()};
}

/** The rows that contain every word of `search`, best matches first. Without a search, all by name. */
export function findRows (rows, search) {
	const words = search.toLowerCase().split(/\s+/).filter(Boolean);
	const rank = ({name, book}) => {
		const at = name.toLowerCase().indexOf(words[0]);
		return (at === 0 ? 0 : at > 0 ? 2 : 4) + (book ? 0 : 1);
	};
	return rows
		.filter(({text}) => words.every(word => text.includes(word)))
		.map(row => ({row, rank: words.length ? rank(row) : 0}))
		.sort((a, b) => a.rank - b.rank || compare(a.row.name, b.row.name) || compare(a.row.source, b.row.source))
		.map(it => it.row);
}

export class Database {
	/**
	 * @param library The custom books.
	 * @param pSite The site's code once it has loaded: the preview frame's window (or globalThis in tests).
	 */
	constructor (library, pSite, {store = defaultStore} = {}) {
		Object.assign(this, {library, _pSite: pSite, _store: store, _cache: new Map(), _sources: {}});
		this._pCopies = pSite.then(site => {
			this._site = site;
			return new Copies(site, (...args) => this.pFind(...args));
		});
	}

	/** Do something once and remember the result, unless it fails. */
	_pOnce (key, pFn) {
		if (!this._cache.has(key)) this._cache.set(key, pFn().catch(e => { this._cache.delete(key); throw e; }));
		return this._cache.get(key);
	}

	pRead (path) {
		return this._pOnce(path, async () => (await this._store.pLoad(path)).data);
	}

	// ----- Finding entries -----

	/** The official entries of a type as they are stored, classes with their features. With a source, only the file of that book is read, if there is one. */
	async _pGetOfficial ({prop, parts, files = [], index}, source = null) {
		if (index) {
			const byBook = await this.pRead(index);
			const only = source && Object.keys(byBook).find(it => isSameText(it, source));
			files = (only ? [byBook[only]] : Object.values(byBook)).map(file => index.replace(/[^/]*$/, file));
		}
		return (await Promise.all(files.map(async file => {
			const data = await this.pRead(file);
			const ents = data[prop] ?? [];
			return parts ? parts.join(ents, data[parts.prop] ?? []) : ents;
		}))).flat();
	}

	/** Any entry as it is stored, or undefined. `like` tells apart those with the same name, such as {className: "Fighter", classSource: "XPHB"}. */
	async pFind (prop, name, source, like = {}) {
		if (!name || !source) return undefined;
		const own = this.library.findEntry(prop, name, source);
		if (own) return own;
		const type = getType(prop);
		const byKey = await this._pOnce(`find ${keyOf(prop, source)}`, async () => Map.groupBy(await this._pGetOfficial(type, source), ent => keyOf(ent.name, ent.source)));
		const found = byKey.get(keyOf(name, source)) ?? [];
		return found.find(ent => type.scope.every(k => !(k in like) || ent[k] === like[k])) ?? found[0];
	}

	getOwnRows (books = this.library.books) {
		return books.flatMap(book => book.props.map(getType).flatMap(type => book.getEntries(type).map(({ent, index}) => toRow(type, ent, ent.source ?? book.id, book, index))));
	}

	/** Rows of the given types (or all), from every book. */
	async pGetRows (props = allTypes().map(it => it.prop)) {
		await this._pCopies; // the site's code also names the books
		const official = await Promise.all(props.map(prop => this._pOnce(`rows ${prop}`, async () => {
			const type = getType(prop);
			return (await this._pGetOfficial(type)).map(ent => toRow(type, ent, ent.source));
		})));
		return [...this.getOwnRows().filter(it => props.includes(it.type.prop)), ...official.flat()];
	}

	/** Every named block of text (such as a creature's actions) in the entries of some types. A block that several have is listed once. */
	async pGetBlocks (types) {
		const out = new Map();
		for (const row of findRows(await this.pGetRows(types.map(it => it.prop)), "")) {
			const full = await this.pResolve(row.type.prop, row.ent).catch(() => row.ent);
			for (const {id, read} of row.type.fields.filter(it => it.widget === "blocks")) {
				const blocks = read(full);
				for (const block of Array.isArray(blocks) ? blocks : []) {
					if (!block.name) continue;
					const key = `${id} ${JSON.stringify(block)}`;
					const known = out.get(key);
					if (known) known.others++;
					else out.set(key, {id, block, row, others: 0});
				}
			}
		}
		return [...out.values()];
	}

	/** The different values that the custom books use somewhere, such as every language. `read` gives an entry's list of them. */
	getUsed (prop, read) {
		return [...new Set(this.library.books.flatMap(book => (book.data[prop] ?? []).flatMap(ent => read(ent) ?? [])).filter(it => typeof it === "string"))].sort();
	}

	// ----- Full entries -----

	async pResolve (prop, ent) {
		return ent._copy ? (await this._pCopies).pResolve(prop, ent) : structuredClone(ent);
	}

	async pMakeCopy (prop, full, stored) {
		return (await this._pCopies).pMakeCopy(prop, full, stored);
	}

	/** A row's entry as the site shows it, with what official ones keep in other files, such as their lore. */
	async pGetFull ({type, ent, book}) {
		const full = await this.pResolve(type.prop, ent);
		if (book) return full;
		await type.pComplete?.(full, path => this.pRead(path));
		const site = await this._pSite;
		const entity = {...ent, name: type.getFluffName?.(ent) ?? ent.name};
		const fluff = await site.Renderer.utils.pGetFluff({entity: site.JSON.parse(JSON.stringify(entity)), fluffProp: `${type.fluffProp ?? type.prop}Fluff`});
		const {entries, images} = JSON.parse(JSON.stringify(fluff ?? {}));
		if (entries?.length || images?.length) full.fluff = {...(entries?.length ? {entries} : {}), ...(images?.length ? {images} : {})};
		return full;
	}

	/** How the site's text links to an entry, shown as `text`: {@spell Fireball|XPHB|a ball of fire}. Leaves out what the site doesn't need. */
	getLink ({type, ent, source}, text = ent.name) {
		const tag = this._site.Parser.getPropTag(type.prop);
		const isName = isSameText(text, ent.name);
		return `{@${tag} ${this._site.DataUtil.generic.getUidPacked({name: isName ? text : ent.name, source}, tag, {isMaintainCase: true, displayName: isName ? null : text})}}`;
	}

	// ----- Books -----

	/** {short, name, color, isHidden} of a book, custom or official. */
	getSource (id) {
		const book = this.library.books.find(it => isSameText(it.id, id));
		if (book) return {short: book.source.abbreviation ?? id, name: book.name, color: book.color, isHidden: false};
		return this._sources[id] ??= this._getOfficialSource(id);
	}

	_getOfficialSource (id) {
		const {document, Parser, FaleriaUtil, getComputedStyle} = this._site;
		const sample = document.body.appendChild(document.createElement("i"));
		sample.className = Parser.sourceJsonToSourceClassname(id);
		const {color} = getComputedStyle(sample);
		sample.remove();
		return {short: Parser.sourceJsonToAbv(id), name: Parser.sourceJsonToFull(id), color, isHidden: !!FaleriaUtil?.isDisabledSource(id)};
	}
}
