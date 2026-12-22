import {allTypes, compareTypes, getType} from "./types/index.js";
import {findRows} from "./database.js";
import {h, icon, iconButton, menuButton} from "./dom.js";
import {pPickOfficialBook, rowContent} from "./pickers.js";

/** The left side: which books to look in, the search, and the entries by type. */

const MAIN_TYPES = ["spell", "item", "monster", "class", "subclass", "race", "subrace", "feat", "background"];
const FIRST_ROWS = 60;
const MORE_ROWS = 300;

/**
 * @param actions
 *  pOpen(row), pCopy(row)
 *  pNew(type)
 *  onBook(book)           another custom book was chosen
 *  isOpen(row)            whether this is the entry being edited
 */
export class List {
	constructor (database, book, actions) {
		/** Where to look: a custom book, the ID of an official one, or null for all of them. */
		this.scope = book;
		Object.assign(this, {el: h("nav", {class: "list", ariaLabel: "Entries"}), _database: database, _book: book, _actions: actions, _toggled: new Set(), _limits: {}});
		this._rows = h("div", {class: "rows"});
		this._search = h("input", {type: "search", placeholder: "Search", ariaLabel: "Search", oninput: () => { this._limits = {}; this.draw(); }});
		this._top = h("div", {class: "list-top"});
		this.el.append(this._top, h("div", {class: "list-bar"},
			h("label", {class: "search"}, icon("search"), this._search),
			menuButton([icon("add"), "New"], () => {
				const [main, others] = [true, false].map(isMain => allTypes().filter(it => it.fields.length && MAIN_TYPES.includes(it.prop) === isMain).map(it => [it.label, () => actions.pNew(it)]));
				return [...main, null, ...others];
			}, {class: "button main"}),
		), this._rows);
		this._drawTop();
	}

	get _isBook () { return typeof this.scope === "object" && this.scope !== null; }

	setScope (scope) {
		this.scope = scope;
		this._toggled.clear();
		this._limits = {};
		if (this._isBook) this._actions.onBook(this._book = scope);
		this._drawTop();
		this.draw();
	}

	_drawTop () {
		const source = typeof this.scope === "string" ? this._database.getSource(this.scope) : null;
		const name = this._isBook ? this.scope.name : source?.name ?? "All books";
		const dot = h("span", {class: "dot"});
		dot.style.background = (this._isBook ? this.scope.color : source?.color) ?? "";
		this._top.replaceChildren(menuButton([dot, h("span", {class: "book-name"}, name), icon("down")], () => [
			["All books, yours and official", () => this.setScope(null)],
			null,
			...this._database.library.books.map(it => [it.name, () => this.setScope(it)]),
			null,
			["An official book...", async () => {
				const id = await pPickOfficialBook({database: this._database, preview: () => {}});
				if (id) this.setScope(id);
			}],
		], {class: "book-button", title: "Choose where to look"}));
		this._search.placeholder = this._isBook ? "Search this book" : source ? "Search this book" : "Search everything";
	}

	async draw () {
		const drawing = this._drawing = {};
		const {scope} = this;
		const {scrollTop} = this._rows;
		const isAll = scope === null;
		let rows;
		if (this._isBook) rows = this._database.getOwnRows([scope]);
		else {
			const timer = setTimeout(() => this._rows.replaceChildren(h("p", {class: "hint"}, "Reading the books...")), 150);
			rows = await this._database.pGetRows();
			clearTimeout(timer);
			if (this._drawing !== drawing) return; // something else was asked for meanwhile
			if (!isAll) rows = rows.filter(it => it.source === scope);
		}

		const search = this._search.value.trim();
		const groups = Map.groupBy(findRows(rows, search), it => getType(it.type.listedUnder ?? it.type.prop));
		const isOpenByDefault = !!search || !isAll;
		this._rows.replaceChildren(...[...groups].sort(([a], [b]) => compareTypes(a.prop, b.prop)).flatMap(([type, found]) => {
			const isOpen = isOpenByDefault !== this._toggled.has(type);
			const limit = this._limits[type.prop] ?? (isAll ? FIRST_ROWS : MORE_ROWS);
			return [
				h("button", {
					type: "button",
					class: "group-head",
					ariaExpanded: String(isOpen),
					onclick: () => { this._toggled[this._toggled.has(type) ? "delete" : "add"](type); this.draw(); },
				}, icon("open"), type.plural, h("span", {class: "count"}, found.length.toLocaleString("en"))),
				...(isOpen ? found.slice(0, limit).map(row => this._drawRow(row, isAll)) : []),
				isOpen && found.length > limit && h("button", {type: "button", class: "text-button", onclick: () => { this._limits[type.prop] = limit + MORE_ROWS; this.draw(); }}, `Show more (${(found.length - limit).toLocaleString("en")})`),
			];
		}).filter(Boolean));
		if (!groups.size) this._rows.append(h("p", {class: "hint"}, search ? "Nothing found here." : "This book is empty. Add something with \"New\"."));
		if (search && !isAll) this._rows.append(h("button", {type: "button", class: "text-button", onclick: () => this.setScope(null)}, icon("search"), "Search all books"));
		this._rows.scrollTop = scrollTop;
	}

	_drawRow (row, isAll) {
		const {name, info} = row;
		return h("div", {class: "row", ariaCurrent: String(this._actions.isOpen(row))},
			h("button", {type: "button", class: "row-main", title: name, onclick: () => this._actions.pOpen(row)}, isAll
				? rowContent(this._database, row)
				: [h("span", {class: "row-name"}, name), h("span", {class: "row-info"}, info)]),
			iconButton("copy", `Copy ${name} to a book...`, () => this._actions.pCopy(row)),
		);
	}
}
