import * as defaultStore from "./store.js";
import {asList} from "./fields.js";
import {Copies} from "./copies.js";
import {allTypes, getType} from "./types/index.js";
import {getHideRows} from "./config.js";

/** Everything the site knows: the custom books, and the official ones in data/, which are only read when they are needed. */

const isSameText = (a, b) => a.toLowerCase() === b.toLowerCase();
const {compare} = new Intl.Collator();
/** What the kinds of official books are called here. All adventures are one kind, and everything else is "Other". */
const BOOK_KINDS = {"core": "Core rules", "supplement": "Supplements", "supplement-alt": "Supplements", "homecraft": "Supplements", "recipe": "Supplements", "setting": "Settings", "setting-alt": "Settings"};
const ADVENTURES = "Adventures";

const keyOf = (name, source) => `${name}|${source}`.toLowerCase();

/** What lists show of an entry. `book` and `index` say where a custom one is; official ones have no book. */
function toRow (type, ent, source, book = null, index = -1) {
	const [name, info] = [type.displayName(ent), type.info(ent)];
	return {type, ent, source, book, index, name, info, text: `${name} ${info} ${source}`.toLowerCase()};
}

const compareRows = (a, b) => compare(a.name, b.name) || compare(a.source, b.source);

/** The rows that contain every word of `search`, best matches first. Without a search, all by name. */
export function findRows (rows, search) {
	const words = search.toLowerCase().split(/\s+/).filter(Boolean);
	const rank = ({name, book}) => {
		const at = name.toLowerCase().indexOf(words[0]);
		return (at === 0 ? 0 : at > 0 ? 2 : 4) + (book ? 0 : 1);
	};
	// Sorting each rank by itself is quick, because the official rows are in order already
	const ranks = [[], [], [], [], [], []];
	for (const row of rows) if (words.every(word => row.text.includes(word))) ranks[words.length ? rank(row) : 0].push(row);
	return ranks.flatMap(it => it.sort(compareRows));
}

export class Database {
	/**
	 * @param library The custom books.
	 * @param pSite The site's code once it has loaded: the preview frame's window (or globalThis in tests).
	 */
	constructor (library, pSite, {store = defaultStore} = {}) {
		Object.assign(this, {library, _pSite: pSite, _store: store, _cache: new Map()});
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
		const byKey = await this._pOnce(`find ${keyOf(prop, source)}`, async () => Map.groupBy(await this._pGetOfficial(type, source), ent => keyOf(ent.name, type.getSource(ent))));
		const found = byKey.get(keyOf(name, source)) ?? [];
		return found.find(ent => type.scope.every(k => !(k in like) || ent[k] === like[k])) ?? found[0];
	}

	getOwnRows (books = this.library.books) {
		return books.flatMap(book => book.props.map(getType).flatMap(type => book.getEntries(type).map(({ent, index}) => toRow(type, ent, type.getSource(ent) ?? book.id, book, index))));
	}

	/** Rows of the given types (or all), from every book. */
	async pGetRows (props = allTypes().map(it => it.prop)) {
		await this._pCopies; // the site's code also names the books
		const official = await Promise.all(props.map(prop => this._pOnce(`rows ${prop}`, async () => {
			const type = getType(prop);
			return (await this._pGetOfficial(type)).map(ent => toRow(type, ent, type.getSource(ent))).sort(compareRows);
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

	/** What hides an entry on the site (see config.js), with what is hidden along with it, such as the subraces of a race. */
	async pGetHideRows ({type, ent, source, book}) {
		const others = !type.followers ? [] : book ? this.getOwnRows() : (await this.pGetRows([type.followers])).filter(it => !it.book);
		const refersToIt = it => it.type.pointers(it.ent).some(({prop, name, source: from}) => prop === type.prop && isSameText(name, ent.name) && isSameText(from, source));
		const followers = others.filter(it => it.type.prop === type.followers && refersToIt(it));
		return [{type, ent, source}, ...followers].flatMap(it => getHideRows(it.type, it.ent, it.source));
	}

	/** What the filters of a type look at for each row: {row, values}, with a list of values per filter. Entries based on another one count with what they get from it. */
	async pGetFilterValues ({filters}, rows) {
		const files = await Promise.all(filters.map(it => it.path && this.pRead(it.path)));
		return Promise.all(rows.map(async row => {
			const full = row.ent._copy ? row.full ??= await this.pResolve(row.type.prop, row.ent).catch(() => row.ent) : row.ent;
			return {row, values: filters.map((it, i) => asList(it.read(full, files[i])))};
		}));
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
		const entity = {...ent, name: type.getFluffName?.(ent) ?? ent.name, source: type.getSource(ent)};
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
		const {config} = this.library;
		const isHidden = config.isBookHidden(id);
		const book = this.library.getBook(id);
		if (book) return {short: book.source.abbreviation ?? id, name: book.name, color: book.color, isHidden};
		const {Parser} = this._site;
		return {short: Parser.sourceJsonToAbv(id), name: Parser.sourceJsonToFull(id), color: config.colors[id] ?? this.getDefaultColor(id), isHidden};
	}

	/** The site's own color for an official book, as "#rrggbb", or null. */
	getDefaultColor (id) {
		this._colors ??= this._site.getDefaultColors?.() ?? {};
		return this._colors[id] ?? null;
	}

	async pGetOfficialIds () { return Object.keys((await this._pSite).Parser.SOURCE_JSON_TO_FULL); }

	/** Every official book, by name: [{id, name, kind, published}]. */
	pGetOfficialBooks () {
		return this._pOnce("books", async () => {
			const [{Parser}, {book}, {adventure}] = await Promise.all([this._pSite, this.pRead("data/books.json"), this.pRead("data/adventures.json")]);
			const out = new Map(Object.entries(Parser.SOURCE_JSON_TO_FULL).map(([id, name]) => [id, {id, name, kind: "Other", published: ""}]));
			for (const [ents, getKind] of [[book, it => BOOK_KINDS[it.group] ?? "Other"], [adventure, () => ADVENTURES]]) {
				for (const it of ents) out.set(it.source, {id: it.source, name: it.name, kind: getKind(it), published: it.published ?? ""});
			}
			// A collection of adventures is one too: "TftYP" for "TftYP-AtG" and the others in it
			const all = [...out.values()];
			for (const it of all) if (it.kind === "Other" && all.some(({id, kind}) => kind === ADVENTURES && id.startsWith(`${it.id}-`))) it.kind = ADVENTURES;
			return all.sort((a, b) => compare(a.name, b.name));
		});
	}
}
