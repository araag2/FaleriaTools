import {allTypes, compareTypes, getType} from "./types/index.js";
import {findRows} from "./database.js";
import {h, icon, iconButton, menuButton} from "../shared/dom.js";
import {pPickOfficialBook, rowContent} from "./pickers.js";

/** The left side: which books to look in, the search and filters, and the entries by type. */

const MAIN_TYPES = ["spell", "item", "monster", "class", "subclass", "race", "subrace", "feat", "background", "charoption"];
const FIRST_ROWS = 25; // of each type, while looking in all books
const MORE_ROWS = 300;
const STATUSES = [["", "Any status"], ["shown", "Shown on the site"], ["hidden", "Hidden on the site"]];

const groupOf = row => getType(row.type.listedUnder ?? row.type.prop);

/**
 * @param actions
 *  pOpen(row), pCopy(row), pNew(type), pImport()
 *  onBook(book)                      another custom book was chosen
 *  getBookMenu(scope)                what can be done with the chosen book, as menu items
 *  pNewBook()
 *  isOpen(row)                       whether this is the entry being edited
 *  whyHidden(row)                    see config.js
 *  pSetHidden(rows, isHidden)        hide or show entries on the site
 *  pSetSectionHidden(types, source, isHidden)   the same for everything of some types in a book
 */
export class List {
	constructor (database, book, actions) {
		/** Where to look: a custom book, the ID of an official one, or null for all of them. */
		this.scope = book ?? null;
		Object.assign(this, {el: h("nav", {class: "list", ariaLabel: "Entries"}), _database: database, _actions: actions, _toggled: new Set(), _limits: {}});
		/** What the filters are set to, or null if they are closed. `picks` are the chosen values, by the label of the filter. */
		this._filter = null;
		this._rows = h("div", {class: "rows"});
		this._filters = h("div", {class: "filters", hidden: true});
		this._search = h("input", {type: "search", placeholder: "Search", ariaLabel: "Search", oninput: () => { this._limits = {}; this.draw(); }});
		this._top = h("div", {class: "list-top"});
		this._filterButton = iconButton("filter", "Filter", () => {
			this._filter = this._filter ? null : {type: "", status: "", picks: {}};
			this._limits = {};
			this.draw();
		});
		this.el.append(this._top, h("div", {class: "list-bar"},
			h("label", {class: "search"}, icon("search"), this._search),
			this._filterButton,
			menuButton([icon("add"), "New"], () => {
				const [main, others] = [true, false].map(isMain => allTypes().filter(it => it.fields.length && MAIN_TYPES.includes(it.prop) === isMain).map(it => [it.label, () => actions.pNew(it)]));
				return [...main, ["Something else", others], null, ["Import...", actions.pImport]];
			}, {class: "button main"}),
		), this._filters, this._rows);
		this.drawTop();
	}

	get _isBook () { return typeof this.scope === "object" && this.scope !== null; }

	/** The ID of the book, or null for all of them. */
	get _source () { return this._isBook ? this.scope.id : this.scope; }

	setScope (scope) {
		this.scope = scope;
		this._toggled.clear();
		this._limits = {};
		if (this._isBook) this._actions.onBook(scope);
		this.drawTop();
		this.draw();
	}

	/** Draw the name of the book, which opens the menu to choose another one. */
	drawTop () {
		const source = this._source && this._database.getSource(this._source);
		const label = ({name, color, isHidden}) => {
			const dot = h("span", {class: "dot"});
			dot.style.background = color ?? "";
			return [dot, h("span", {class: "book-name"}, name), isHidden && h("span", {class: "sign", title: "Hidden on the site"}, icon("hidden"))];
		};
		this._top.replaceChildren(
			menuButton([...(source ? label(source) : [icon("books"), h("span", {class: "book-name"}, "All books")]), icon("down")], () => [
				[[icon("books"), "All books, yours and official"], () => this.setScope(null), {isCurrent: this.scope === null}],
				null,
				...this._database.library.books.map(it => [label(this._database.getSource(it.id)), () => this.setScope(it), {isCurrent: it === this.scope}]),
				[[icon("add"), "New book..."], this._actions.pNewBook],
				null,
				["An official book...", async () => {
					const id = await pPickOfficialBook({database: this._database, preview: () => {}});
					if (id) this.setScope(id);
				}],
			], {class: "book-button", title: "Choose where to look"}),
			...(source ? [menuButton(icon("more"), () => this._actions.getBookMenu(this.scope), {class: "icon-button", title: "This book", ariaLabel: "This book"})] : []),
		);
	}

	async _pGetRows () {
		if (this._isBook) return this._database.getOwnRows([this.scope]);
		const timer = setTimeout(() => this._rows.replaceChildren(h("p", {class: "hint"}, "Reading the books...")), 150);
		try {
			const rows = await this._database.pGetRows();
			return this.scope === null ? rows : rows.filter(it => it.source === this.scope);
		} finally {
			clearTimeout(timer);
		}
	}

	async draw () {
		const drawing = this._drawing = {};
		const {scrollTop} = this._rows;
		const all = await this._pGetRows();
		const filtered = await this._pFilter(all);
		if (this._drawing !== drawing) return; // something else was asked for meanwhile

		const isAll = this.scope === null;
		const search = this._search.value.trim();
		const totals = Map.groupBy(all, groupOf);
		const groups = [...Map.groupBy(filtered.rows, groupOf)]
			.map(([type, rows]) => [type, findRows(rows, search)])
			.filter(([, found]) => found.length)
			.sort(([a], [b]) => compareTypes(a.prop, b.prop));
		const isNarrowed = !!search || filtered.isNarrowed;
		const isOpenByDefault = !isAll || isNarrowed;
		this._drawFilters(filtered);
		this._rows.replaceChildren(...groups.flatMap(([type, found]) => {
			const isOpen = isOpenByDefault !== this._toggled.has(type);
			const limit = this._limits[type.prop] ?? (isAll ? FIRST_ROWS : MORE_ROWS);
			return [
				this._drawGroupHead(type, found, {isOpen, isNarrowed, isWhole: !isAll && found.length === totals.get(type).length}),
				...(isOpen ? found.slice(0, limit).map(row => this._drawRow(row, isAll)) : []),
				isOpen && found.length > limit && h("button", {type: "button", class: "text-button", onclick: () => { this._limits[type.prop] = limit + MORE_ROWS; this.draw(); }}, `Show more (${(found.length - limit).toLocaleString("en")})`),
			];
		}).filter(Boolean));
		if (!groups.length) this._rows.append(h("p", {class: "hint"}, isNarrowed ? "Nothing found here." : "This book is empty. Add something with \"New\"."));
		if (search && !isAll) this._rows.append(h("button", {type: "button", class: "text-button", onclick: () => this.setScope(null)}, icon("search"), "Search all books"));
		this._rows.scrollTop = scrollTop;
	}

	// ----- Filters -----

	/** The rows that the filters leave, and what the filters can be set to. */
	async _pFilter (rows) {
		if (!this._filter) return {rows, isNarrowed: false};
		const {type: prop, status, picks} = this._filter;
		const types = [...Map.groupBy(rows, groupOf)].sort(([a], [b]) => compareTypes(a.prop, b.prop)).map(([type, {length}]) => ({value: type.prop, label: type.plural, count: length}));
		let filters = [];
		if (prop) {
			const type = getType(prop);
			const found = await this._database.pGetFilterValues(type, rows.filter(it => groupOf(it) === type));
			const picked = type.filters.map(it => picks[it.label] ?? "");
			const isMatch = (values, except = -1) => picked.every((pick, i) => i === except || !pick || values[i].some(it => String(it) === pick));
			// Each one counts what the others leave
			filters = type.filters.map((it, i) => ({label: it.label, options: getOptions(it, found.filter(({values}) => isMatch(values, i)).map(({values}) => values[i]), picked[i]), pick: picked[i]}));
			rows = found.filter(({values}) => isMatch(values)).map(it => it.row);
		}
		if (status) rows = rows.filter(it => !this._actions.whyHidden(it) === (status === "shown"));
		return {rows, types, filters, isNarrowed: !!(prop || status)};
	}

	_drawFilters ({types, filters}) {
		this._filterButton.ariaPressed = String(!!this._filter);
		this._filters.hidden = !this._filter;
		if (!this._filter) return this._filters.replaceChildren();
		const focused = this._filters.contains(document.activeElement) && document.activeElement.ariaLabel;
		const select = (label, options, value, set) => h("select", {
			ariaLabel: label,
			class: value ? "is-set" : "",
			onchange: evt => { set(evt.target.value); this._limits = {}; this.draw(); },
		}, options.map(([id, text]) => h("option", {value: id, selected: id === value}, text)));
		const countLabel = ({value, label, count}) => [value, `${label} (${count.toLocaleString("en")})`];
		this._filters.replaceChildren(
			select("Type", [["", "All types"], ...types.map(countLabel)], this._filter.type, val => Object.assign(this._filter, {type: val, picks: {}})),
			...filters.filter(it => it.options.length > 1 || it.pick).map(({label, options, pick}) => select(label, [["", `Any ${label === label.toUpperCase() ? label : label.toLowerCase()}`], ...options.map(countLabel)], pick, val => { this._filter.picks[label] = val; })),
			select("On the site", STATUSES, this._filter.status, val => { this._filter.status = val; }),
		);
		if (focused) [...this._filters.children].find(it => it.ariaLabel === focused)?.focus();
	}

	// ----- Rows -----

	/** `isWhole`: these are all of the type in the book, which can be hidden with one rule. */
	_drawGroupHead (type, found, {isOpen, isNarrowed, isWhole}) {
		const source = this._source;
		const countHidden = () => found.filter(it => this._actions.whyHidden(it)).length;
		const isBookHidden = source && this._database.getSource(source).isHidden;
		// Not for everything there is: that is what the Sources tab is for
		const canHide = !isBookHidden && (source || isNarrowed) && found.some(it => it.type.canHide);
		const setHidden = isHidden => () => isWhole
			? this._actions.pSetSectionHidden([type, ...allTypes().filter(it => it.listedUnder === type.prop)], source, isHidden)
			: this._actions.pSetHidden(found.filter(it => it.type.canHide && !this._actions.whyHidden(it) === isHidden), isHidden);
		const what = isWhole ? `all ${type.plural.toLowerCase()}` : found.length === 1 ? `"${found[0].name}"` : `these ${found.length.toLocaleString("en")}`;
		const hidden = source && !isBookHidden ? countHidden() : 0;
		return h("div", {class: "group-head"},
			h("button", {
				type: "button",
				ariaExpanded: String(isOpen),
				onclick: () => { this._toggled[this._toggled.has(type) ? "delete" : "add"](type); this.draw(); },
			}, icon("open"), type.plural, h("span", {class: "count"}, `${found.length.toLocaleString("en")}${hidden ? hidden === found.length ? ", hidden" : `, ${hidden} hidden` : ""}`)),
			canHide && menuButton(icon("more"), () => {
				const count = countHidden();
				return [
					count < found.length && [[icon("hidden"), `Hide ${what} on the site`], setHidden(true)],
					count > 0 && [[icon("shown"), `Show ${what} on the site`], setHidden(false)],
				];
			}, {class: "icon-button", title: type.plural, ariaLabel: `More for ${type.plural.toLowerCase()}`}),
		);
	}

	_drawRow (row, isAll) {
		const {name, info, type} = row;
		const why = this._actions.whyHidden(row);
		return h("div", {class: `row${why ? " is-hidden" : ""}`, ariaCurrent: String(this._actions.isOpen(row))},
			h("button", {type: "button", class: "row-main", title: name, onclick: () => this._actions.pOpen(row)}, isAll
				? rowContent(this._database, row)
				: [h("span", {class: "row-name"}, name), h("span", {class: "row-info"}, info)]),
			iconButton("copy", `Copy ${name} to a book...`, () => this._actions.pCopy(row)),
			type.canHide && iconButton(why ? "hidden" : "shown", why ? "Hidden on the site. Click to show it" : "Shown on the site. Click to hide it", () => this._actions.pSetHidden([row], !why), {class: `icon-button${why && why !== "book" ? " is-sign" : ""}`}),
		);
	}
}

/** What a filter can be set to: [{value, label, count}], for the values that there are. `all` has a list of them per entry; `pick` is what it is set to. */
function getOptions ({options}, all, pick) {
	const counts = new Map(pick ? [[pick, 0]] : []);
	for (const val of all.flat()) if (val != null) counts.set(String(val), (counts.get(String(val)) ?? 0) + 1);
	const order = new Map(options.map(([value, label], i) => [String(value), {label, i}]));
	return [...counts]
		.map(([value, count]) => ({value, count, label: order.get(value)?.label ?? (value ? value[0].toUpperCase() + value.slice(1) : "None"), rank: order.get(value)?.i ?? Infinity}))
		.sort((a, b) => a.rank - b.rank || a.label.localeCompare(b.label, "en", {numeric: true}));
}
