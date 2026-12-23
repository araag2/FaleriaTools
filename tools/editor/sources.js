import {bookTag, h, icon, iconButton, menuButton} from "../shared/dom.js";

/** The "Sources" tab: every book the site knows, whether the site shows it, and in which color. Changes are saved right away. */

const OWN = "Your books";
const KINDS = [OWN, "Core rules", "Supplements", "Settings", "Adventures", "Other"];
const STATUSES = [[null, "All"], ["shown", "Shown"], ["hidden", "Hidden"]];

/** `actions` are those of book-actions.js. */
export class Sources {
	constructor (database, actions) {
		Object.assign(this, {el: h("main", {class: "sources"}), _database: database, _actions: actions, _status: null, _folded: new Set()});
		this._search = h("input", {type: "search", placeholder: "Search books", ariaLabel: "Search books", oninput: () => this.draw()});
		this._segments = h("div", {class: "segments"});
		this._rows = h("div", {class: "source-rows"});
		this.el.append(h("div", {class: "sources-page"},
			h("header", {class: "sources-head"},
				h("div", {},
					h("h1", {}, "Sources"),
					h("p", {class: "hint"}, "Choose which books the site shows. Changes are saved right away, and go online when you publish them."),
				),
				h("div", {class: "buttons"},
					menuButton(icon("more"), () => [
						["Show every book", () => this._pSetHidden(this._all, false)],
						["Hide every official book...", () => this._pSetHidden(this._all.filter(it => !it.book), true)],
					], {class: "icon-button", title: "All books", ariaLabel: "All books"}),
					h("button", {type: "button", class: "button main", onclick: actions.pCreate}, icon("add"), "New book"),
				),
			),
			h("div", {class: "sources-bar"}, h("label", {class: "search"}, icon("search"), this._search), this._segments),
			this._rows,
		));
	}

	async _pGetAll () {
		const {library} = this._database;
		const own = library.books.map(book => ({id: book.id, name: book.name, kind: OWN, published: "", book}));
		return [...own.sort((a, b) => a.name.localeCompare(b.name)), ...await this._database.pGetOfficialBooks()];
	}

	_isHidden ({id}) { return this._database.library.config.isBookHidden(id); }

	async _pSetHidden (books, isHidden) {
		if (await this._actions.pSetHidden(books.map(it => it.id), isHidden) !== false) this.draw();
	}

	async draw () {
		this._all = await this._pGetAll();
		const words = this._search.value.toLowerCase().split(/\s+/).filter(Boolean);
		const matching = this._all.filter(it => {
			const text = `${it.name} ${it.id} ${this._database.getSource(it.id).short}`.toLowerCase();
			return words.every(word => text.includes(word));
		});
		this._segments.replaceChildren(...STATUSES.map(([id, label]) => {
			const count = matching.filter(it => !id || this._isHidden(it) === (id === "hidden")).length;
			return h("button", {type: "button", ariaSelected: String(id === this._status), onclick: () => { this._status = id; this.draw(); }}, label, h("span", {class: "count"}, String(count)));
		}));
		const found = matching.filter(it => !this._status || this._isHidden(it) === (this._status === "hidden"));
		const groups = Map.groupBy(found, it => it.kind);
		const {scrollTop} = this.el;
		this._rows.replaceChildren(...KINDS.filter(it => groups.has(it)).map(kind => this._drawGroup(kind, groups.get(kind), !!words.length)));
		if (!found.length) this._rows.append(h("p", {class: "hint"}, "No book found."));
		this.el.scrollTop = scrollTop;
	}

	_drawGroup (kind, books, isSearch) {
		const isOpen = isSearch || !this._folded.has(kind);
		const count = h("span", {class: "count"});
		const [show, hide] = [["Show all", false], ["Hide all", true]].map(([label, isHidden]) => h("button", {type: "button", class: "text-button", onclick: () => this._pSetHidden(books, isHidden)}, label));
		const updateCount = () => {
			const hidden = books.filter(it => this._isHidden(it)).length;
			count.textContent = `${books.length}${hidden ? hidden === books.length ? ", hidden" : `, ${hidden} hidden` : ""}`;
			show.hidden = !hidden;
			hide.hidden = hidden === books.length;
		};
		updateCount();
		return h("section", {class: "source-group"},
			h("div", {class: "group-head"},
				h("button", {type: "button", ariaExpanded: String(isOpen), onclick: () => { this._folded[isOpen ? "add" : "delete"](kind); this.draw(); }}, icon("open"), kind, count),
				show,
				hide,
			),
			isOpen && books.map(it => this._drawBook(it, updateCount)),
		);
	}

	_drawBook (it, onToggle) {
		const {id, name, published, book} = it;
		const {config} = this._database.library;
		const {short, color} = this._database.getSource(id);

		const row = h("div", {class: "source-row"});
		const toggle = h("input", {type: "checkbox", role: "switch", class: "switch", checked: !this._isHidden(it), title: "Show it on the site", ariaLabel: `Show ${name} on the site`});
		const updateRow = () => row.classList.toggle("is-hidden", this._isHidden(it));
		// Only this row changes, so that it stays where it is while the list shows only some
		toggle.onchange = async () => {
			await this._actions.pSetHidden([id], !toggle.checked);
			toggle.checked = !this._isHidden(it);
			updateRow();
			onToggle();
		};
		updateRow();

		const swatch = h("input", {type: "color", class: `swatch${color ? "" : " is-empty"}`, value: color ?? "#888888", title: "Color of its name on the site", ariaLabel: `Color of ${name}`, onchange: async evt => { await this._actions.pSetColor(book ?? id, evt.target.value); this.draw(); }});
		const isTagged = config.isTagged(id);
		row.append(
			toggle,
			swatch,
			h("button", {type: "button", class: "source-name", title: "See what is in it", onclick: () => this._actions.open(book ?? id)}, name),
			...(config.colors[id] && !book ? [iconButton("undo", "Use the site's own color again", async () => { await this._actions.pSetColor(id, null); this.draw(); })] : []),
			...(book ? [
				iconButton("star", isTagged ? "In the \"Faleria\" group of the site's source filter. Click to take it out" : "Put it in the \"Faleria\" group of the site's source filter", async () => { await this._actions.pSetTagged(id, !isTagged); this.draw(); }, {class: `icon-button${isTagged ? " is-on" : ""}`, ariaPressed: String(isTagged)}),
				menuButton(icon("more"), () => [
					["Details...", () => this._actions.pEdit(book)],
					["Open", () => this._actions.open(book)],
					null,
					["Delete this book...", () => this._actions.pDelete(book), {isDanger: true}],
				], {class: "icon-button", title: "This book", ariaLabel: `More for ${name}`}),
			] : [h("span", {class: "source-date"}, published.slice(0, 4))]),
			bookTag(short, color, {class: "source-short"}),
		);
		return row;
	}
}
