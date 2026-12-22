import {ChangedOnDiskError, pStart} from "./store.js";
import {Copies, getBase} from "./copies.js";
import {Form, FormError, clone, isSame} from "./fields.js";
import {Library} from "./books.js";
import {allTypes, compareTypes, getType} from "./types/index.js";
import {drawForm} from "./widgets.js";
import {h, icon, iconButton, menuButton, pAsk, pConfirm, pTell, toast} from "./dom.js";

/** The window: tabs, book picker, list, form and preview. */

const TABS = [["books", "My books"], ["official", "Official"], ["sources", "Sources"]];
const PREVIEW_DELAY = 150;

const state = {
	library: null,
	book: null,
	copies: null,
	search: "",
	closedTypes: new Set(),
	open: null, // the entry being edited, see `Editor`
};

/** Show an unexpected error in the browser's console. */
const logError = e => setTimeout(() => { throw e; });

// ----- Preview -----

const site = {
	frame: h("iframe", {class: "preview-frame", title: "Preview", src: new URL("preview.html", import.meta.url).href}),
	/** The site's code, once it has loaded. */
	pWindow: null,
};
site.pWindow = new Promise(resolve => {
	site.frame.onload = async () => {
		const win = site.frame.contentWindow;
		if (!win.pReady) await new Promise(r => win.addEventListener("siteloaded", r, {once: true}));
		await win.pReady;
		resolve(win);
	};
});

let previewTimer;
function updatePreview (delay = PREVIEW_DELAY) {
	clearTimeout(previewTimer);
	previewTimer = setTimeout(async () => {
		const win = await site.pWindow;
		const {open} = state;
		if (!open) return;
		try {
			win.show(open.type.prop, JSON.stringify(await open.pGetFull()));
			ui.previewNote.textContent = "";
		} catch (e) { // half-typed values are normal here; the last good preview stays
			ui.previewNote.textContent = e instanceof FormError ? e.message : "Can't be shown yet";
			if (!(e instanceof FormError)) logError(e);
		}
	}, delay);
}

// ----- The entry being edited -----

class Editor {
	constructor (book, prop, index) {
		Object.assign(this, {book, index, type: getType(prop), isJson: false, form: null, problem: ""});
		this.saved = book.data[prop][index];
	}

	/** Show an entry in the form: `stored` is how it is kept in the file, which for a copy is only what differs from its base. */
	async pLoad (stored = this.saved) {
		this.stored = stored;
		this.problem = "";
		this.json = JSON.stringify(stored, null, "\t");
		if (!this.type.fields.length) this.isJson = true;
		else {
			try {
				this.form = new Form(this.type.fields, await state.copies.pResolve(stored));
			} catch (e) {
				if (!(e instanceof FormError)) throw e;
				[this.problem, this.isJson, this.form] = [e.message, true, null];
			}
		}
	}

	_parseJson () {
		try {
			const ent = JSON.parse(this.json);
			if (typeof ent !== "object" || !ent || Array.isArray(ent)) throw new Error("it must be a single { ... } object");
			return ent;
		} catch (e) {
			throw new FormError(`The JSON isn't valid: ${e.message}.`);
		}
	}

	/** The entry to store. */
	async pGetStored () {
		if (this.isJson) return this._parseJson();
		const full = this.form.dump();
		return this.stored._copy ? state.copies.pMakeCopy(full, this.stored) : full;
	}

	/** The entry as the site shows it. */
	async pGetFull () {
		return this.isJson ? state.copies.pResolve(this._parseJson()) : this.form.dump();
	}

	async pIsChanged () {
		try {
			return !isSame(await this.pGetStored(), this.saved);
		} catch (e) {
			return true;
		}
	}

	async pSwitchJson () {
		const ent = await this.pGetStored();
		const wasJson = this.isJson;
		this.isJson = !wasJson;
		await this.pLoad(ent);
		if (wasJson && this.isJson) throw new FormError(this.problem || "This type has no form yet.");
	}
}

/** Run something the user asked for, and explain it if it fails. */
async function pTry (title, fn) {
	try {
		return await fn();
	} catch (e) {
		if (e instanceof ChangedOnDiskError) await pOfferReload(e);
		else {
			if (!(e instanceof FormError)) logError(e);
			await pTell(title, e.message);
		}
	}
}

/** The book changed on disk: read it again, and keep what is in the form. */
async function pOfferReload (e) {
	if (!await pConfirm({title: "The file has changed", text: `${e.message} Nothing was overwritten. Read it again? What you have typed stays in the form, so you can save once more.`, yes: "Read it again"})) return;
	await Promise.all(state.library.books.map(book => state.library.pReload(book)));
	const {open} = state;
	if (open) {
		const index = open.book.find(open.type.prop, open.saved.name);
		if (index < 0) closeEntry();
		else Object.assign(open, {index, saved: open.book.data[open.type.prop][index]});
	}
	drawList();
	updateDirty();
}

// ----- Actions -----

/** Ask what to do with unsaved changes. False if the user wants to stay. */
async function pLeave () {
	if (!state.open || !await state.open.pIsChanged()) return true;
	const answer = await pAsk({
		title: `Save changes to "${state.open.saved.name}"?`,
		buttons: [["", "Cancel"], ["discard", "Don't save"], ["save", "Save", "main"]],
	});
	return answer === "discard" || (answer === "save" && !!await pSave());
}

async function pOpenEntry (prop, index) {
	if (!await pLeave()) return;
	const open = new Editor(state.book, prop, index);
	await open.pLoad();
	state.open = open;
	document.body.classList.remove("is-list-open");
	drawList();
	drawEntry();
}

function closeEntry () {
	state.open = null;
	drawEntry();
}

const pSave = () => pTry("Can't save", async () => {
	const {open} = state;
	if (!open) return false;
	const saved = await state.library.pSaveEntry(open.book, open.type.prop, open.index, await open.pGetStored(), pConfirm);
	if (!saved) return false;
	open.saved = saved.ent;
	open.stored = saved.ent;
	drawList();
	drawHead();
	updateDirty();
	toast(`Saved "${saved.ent.name}".${saved.moved ? ` ${saved.moved} creature(s) based on it now use the new name.` : ""}`);
	return true;
});

/** Add an entry to the book and open it. */
const pAdd = (prop, ent) => pTry("Can't create this", async () => {
	if (!await pLeave()) return;
	closeEntry();
	const index = await state.library.pAdd(state.book, prop, {...ent, name: state.book.uniqueName(prop, ent.name)});
	await pOpenEntry(prop, index);
	ui.entry.querySelector(".form input")?.select();
});

const pDuplicate = () => pTry("Can't duplicate this", async () => {
	const {book, type, index} = state.open;
	if (!await pLeave()) return;
	closeEntry();
	await pOpenEntry(type.prop, await state.library.pDuplicate(book, type.prop, index));
});

const pRemove = () => pTry("Can't delete this", async () => {
	const {book, type, index, saved} = state.open;
	const copies = type.canCopy ? state.library.findCopies(type.prop, saved.name, saved.source ?? book.id) : [];
	const warning = copies.length ? ` ${copies.map(it => it.ent.name).slice(0, 5).join(", ")}${copies.length > 5 ? "..." : ""} will stop working on the site, because ${copies.length === 1 ? "it is" : "they are"} based on it.` : "";
	if (!await pConfirm({title: `Delete "${saved.name}"?`, text: `It is removed from ${book.name}.${warning}`, yes: "Delete", isDanger: true})) return;
	await state.library.pRemove(book, type.prop, index);
	closeEntry();
	drawList();
	toast(`Deleted "${saved.name}".`);
});

const pSwitchJson = () => pTry("Can't switch", async () => {
	try {
		await state.open.pSwitchJson();
	} finally {
		drawEntry();
	}
});

const pRevert = async () => {
	state.open.isJson = false;
	await state.open.pLoad();
	drawEntry();
};

async function pOpenBook (book) {
	if (!await pLeave()) return;
	state.book = book;
	localStorage.setItem("faleria-editor-book", book.id);
	closeEntry();
	drawList();
}

// ----- Drawing -----

const ui = {
	list: h("nav", {class: "list", ariaLabel: "Entries"}),
	entry: h("main", {class: "entry"}),
	previewNote: h("span", {class: "hint"}),
};

function drawApp () {
	const toggle = name => () => document.body.classList.toggle(name);
	document.body.replaceChildren(
		h("header", {class: "top"},
			iconButton("list", "Show the list", toggle("is-list-open"), {class: "icon-button only-small"}),
			h("span", {class: "brand"}, "Faleria"),
			h("div", {class: "tabs", role: "tablist"}, TABS.map(([id, label]) => h("button", {
				type: "button",
				role: "tab",
				ariaSelected: String(id === "books"),
				disabled: id !== "books",
				title: id === "books" ? "" : "Not built yet",
			}, label))),
			iconButton("preview", "Show or hide the preview", toggle("is-preview-toggled")),
		),
		h("div", {class: "panes"},
			ui.list,
			ui.entry,
			h("aside", {class: "preview", ariaLabel: "Preview"}, h("div", {class: "preview-head"}, h("span", {class: "label"}, "On the site"), ui.previewNote), site.frame),
			h("div", {class: "shade", onclick: () => document.body.classList.remove("is-list-open", "is-preview-toggled")}),
		),
	);
	drawList();
	drawEntry();
}

const listRows = h("div", {class: "rows"});

function drawList () {
	const {book, library} = state;
	const color = h("span", {class: "dot"});
	if (book.color) color.style.background = book.color;
	const search = h("input", {type: "search", placeholder: "Search", ariaLabel: "Search this book", value: state.search, oninput: evt => { state.search = evt.target.value; drawRows(); }});
	const isDrawn = ui.list.contains(listRows);
	if (!isDrawn || ui.list.dataset.book !== book.id) {
		ui.list.dataset.book = book.id;
		ui.list.replaceChildren(
			menuButton([color, h("span", {class: "book-name"}, book.name), icon("down")], () => library.books.map(it => [it.name, () => pOpenBook(it)]), {class: "book-button", title: "Choose a book"}),
			h("div", {class: "list-bar"},
				h("label", {class: "search"}, icon("search"), search),
				menuButton([icon("add"), "New"], () => allTypes().filter(it => it.fields.length).map(it => [it.label, () => pAdd(it.prop, it.create(book.id))]), {class: "button main"}),
			),
			listRows,
		);
	}
	drawRows();
}

function drawRows () {
	const {book, open, closedTypes} = state;
	const words = state.search.toLowerCase().split(/\s+/).filter(Boolean);
	const groups = book.props.sort(compareTypes).map(prop => {
		const type = getType(prop);
		const rows = book.data[prop]
			.map((ent, index) => ({ent, index, name: type.displayName(ent), info: type.info(ent)}))
			.filter(it => words.every(word => `${it.name} ${it.info}`.toLowerCase().includes(word)))
			.sort((a, b) => a.name.localeCompare(b.name));
		if (!rows.length) return null;
		const isOpen = words.length > 0 || !closedTypes.has(prop);
		return [
			h("button", {
				type: "button",
				class: "group-head",
				ariaExpanded: String(isOpen),
				onclick: () => {
					closedTypes[closedTypes.has(prop) ? "delete" : "add"](prop);
					drawRows();
				},
			}, icon("open"), type.plural, h("span", {class: "count"}, String(rows.length))),
			isOpen && rows.map(it => h("button", {
				type: "button",
				class: "row",
				ariaCurrent: String(open?.book === book && open.type === type && open.index === it.index),
				onclick: () => pTry("Can't open this", () => pOpenEntry(prop, it.index)),
			}, h("span", {class: "row-name"}, it.name), h("span", {class: "row-info"}, it.info))),
		];
	}).filter(Boolean);
	listRows.replaceChildren(...groups.flat(2).filter(Boolean));
	if (!groups.length) listRows.append(h("p", {class: "hint"}, words.length ? "Nothing found." : "This book is empty. Add something with \"New\"."));
}

const head = h("header", {class: "entry-head"});

function drawHead () {
	const {type, book, saved, stored, isJson, problem} = state.open;
	const base = getBase(stored);
	head.replaceChildren(
		h("div", {class: "entry-title"},
			h("span", {class: "label"}, `${type.label} · ${book.name}`),
			h("h1", {}, type.displayName(saved)),
			base && h("p", {class: "hint"}, `Based on ${base.name} (${base.source}). Only what you change is saved, so later changes to ${base.name} show up here too.`),
			problem && h("p", {class: "hint"}, `The form can't show this entry: ${problem}`),
		),
		h("div", {class: "buttons"},
			menuButton(icon("more"), () => [
				[isJson ? "Edit as a form" : "Edit as JSON", pSwitchJson],
				["Undo all changes", pRevert],
				null,
				["Duplicate", pDuplicate],
				["Delete", pRemove, {isDanger: true}],
			], {class: "icon-button", title: "More", ariaLabel: "More"}),
			h("button", {type: "button", class: "button main save-button", title: "Ctrl+S", onclick: pSave}, "Save"),
		),
	);
}

function drawEntry () {
	const {open} = state;
	document.body.classList.toggle("has-entry", !!open);
	if (!open) {
		ui.entry.replaceChildren(h("div", {class: "empty"}, h("p", {}, "Choose an entry on the left, or add one with \"New\".")));
		return;
	}
	const onChange = () => {
		updateDirty();
		updatePreview();
	};
	drawHead();
	ui.entry.replaceChildren(head, open.isJson
		? h("textarea", {class: "json", spellcheck: false, ariaLabel: "JSON", value: open.json, oninput: evt => { open.json = evt.target.value; onChange(); }})
		: drawForm(open.type, open.form, onChange));
	ui.entry.scrollTop = 0;
	updateDirty();
	updatePreview(0);
}

let dirtyTimer;
/** Show whether there is something to save. */
function updateDirty () {
	clearTimeout(dirtyTimer);
	dirtyTimer = setTimeout(async () => {
		const isDirty = !!state.open && await state.open.pIsChanged();
		document.body.classList.toggle("is-dirty", isDirty);
	}, 100);
}

// ----- Start -----

addEventListener("keydown", evt => {
	if (!(evt.ctrlKey || evt.metaKey) || evt.key.toLowerCase() !== "s") return;
	evt.preventDefault();
	if (!document.querySelector("dialog[open]")) pSave();
});
addEventListener("beforeunload", evt => { if (document.body.classList.contains("is-dirty")) evt.preventDefault(); });

async function pMain () {
	if (!await pStart()) {
		document.body.replaceChildren(h("div", {class: "empty"}, h("h1", {}, "Faleria Editor"), h("p", {}, "The editor runs on your own computer. In your copy of FaleriaTools, open tools/faleria-content.bat.")));
		return;
	}
	const {library, errors} = await Library.pLoad();
	state.library = library;
	state.book = library.books.find(it => it.id === localStorage.getItem("faleria-editor-book")) ?? library.books[0];
	const pCopies = site.pWindow.then(win => new Copies(win, (name, source) => library.findEntry("monster", name, source)));
	// Entries that aren't based on another one don't have to wait for the site's code
	state.copies = {
		pResolve: async ent => ent._copy ? (await pCopies).pResolve(ent) : clone(ent),
		pMakeCopy: async (full, stored) => (await pCopies).pMakeCopy(full, stored),
	};
	drawApp();
	if (errors.length) await pTell("Some books couldn't be read", errors.join("\n"));
}

pMain();
