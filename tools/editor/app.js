import {ChangedOnDiskError, pStart} from "./store.js";
import {Database} from "./database.js";
import {Entry} from "./entry.js";
import {FormError, isSame} from "./fields.js";
import {Library} from "./books.js";
import {List} from "./list.js";
import {drawForm} from "./widgets.js";
import {getBase} from "./copies.js";
import {h, icon, iconButton, menuButton, pAsk, pConfirm, pTell, toast} from "./dom.js";
import {pAskBook, pAskCopy, pPickSource} from "./pickers.js";

/** The window: tabs, list, form and preview, and everything the user can do with an entry. */

const TABS = [["books", "Books"], ["sources", "Sources"]];
const PREVIEW_DELAY = 150;

const state = {
	library: null,
	database: null,
	list: null,
	book: null, // the custom book used last
	open: null, // the entry being edited, see entry.js
	peek: null, // a row to show in the preview for a moment instead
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
		const {open, peek, database} = state;
		if (!open && !peek) return;
		try {
			const full = peek ? await database.pResolve(peek.type.prop, peek.ent) : await open.pGetFull();
			if (state.peek !== peek) return;
			win.show((peek ?? open).type.prop, JSON.stringify(full));
			ui.previewNote.textContent = peek ? peek.name : "";
		} catch (e) { // half-typed values are normal here; the last good preview stays
			ui.previewNote.textContent = e instanceof FormError ? e.message : "Can't be shown yet";
			if (!(e instanceof FormError)) logError(e);
		}
	}, delay);
}

/** Show another entry in the preview, until this is called with null. */
function preview (row) {
	state.peek = row;
	document.body.classList.toggle("has-preview", !!row || !!state.open);
	updatePreview(0);
}

// ----- Actions -----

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
	if (open?.book) {
		const index = open.book.find(open.type.prop, open.saved.name);
		if (index < 0) closeEntry();
		else Object.assign(open, {index, saved: open.book.data[open.type.prop][index]});
	}
	state.list.draw();
	updateDirty();
}

/** Ask what to do with unsaved changes. False if the user wants to stay. */
async function pLeave () {
	if (!state.open || !await state.open.pIsChanged()) return true;
	const answer = await pAsk({
		title: `Save changes to "${state.open.saved.name}"?`,
		buttons: [["", "Cancel"], ["discard", "Don't save"], ["save", "Save", "main"]],
	});
	return answer === "discard" || (answer === "save" && !!await pSave());
}

const pOpenRow = row => pTry("Can't open this", async () => {
	if (!await pLeave()) return;
	state.open = await Entry.pOpen(state.database, row);
	document.body.classList.remove("is-list-open");
	state.list.draw();
	drawEntry();
});

/** Open an entry of a custom book. */
const pOpenEntry = (book, type, index) => pOpenRow({type, book, index, ent: book.data[type.prop][index]});

function closeEntry () {
	state.open = null;
	drawEntry();
}

const pSave = () => pTry("Can't save", async () => {
	const {open} = state;
	if (!open) return false;
	document.activeElement?.dispatchEvent(new Event("commit")); // half-typed values of a list
	if (!open.book) return pCopy({...open, ent: open.saved, source: open.saved.source}, await open.pGetFull());
	const saved = await state.library.pSaveEntry(open.book, open.type.prop, open.index, await open.pGetStored(), pConfirm);
	if (!saved) return false;
	open.saved = saved.ent;
	open.stored = saved.ent;
	state.list.draw();
	drawHead();
	updateDirty();
	toast(`Saved "${saved.ent.name}".${saved.moved ? ` ${saved.moved} creature(s) based on it now use the new name.` : ""}`);
	return true;
});

/** Add an entry to a book and open it. */
const pAdd = (book, type, ent) => pTry("Can't create this", async () => {
	if (!await pLeave()) return;
	closeEntry();
	await pOpenEntry(book, type, await state.library.pAdd(book, type.prop, {...ent, name: book.uniqueName(type.prop, ent.name)}));
	ui.entry.querySelector(".form input")?.select();
});

const pNew = async type => {
	const book = state.list.scope === state.book ? state.book : await pAskBook({library: state.library, book: state.book, title: `New ${type.label.toLowerCase()}`});
	if (book) await pAdd(book, type, type.create(book.id));
};

/** Put a copy of a row's entry in a book the user picks, and open it. `full` is the entry as the copy should be. */
async function pCopy ({type, book: from, ent: original, source}, full) {
	const answer = await pAskCopy({library: state.library, book: state.book, name: full.name, canBase: type.canCopy});
	if (!answer) return false;
	const {book, isBased} = answer;
	let ent = {...type.toOwn(full, book.id), name: book.uniqueName(type.prop, full.name)};
	if (isBased) {
		if (!from && isSame(ent.fluff, original.fluff)) delete ent.fluff; // the site keeps official lore elsewhere
		ent = await state.database.pMakeCopy(type.prop, ent, {name: ent.name, source: book.id, _copy: {name: original.name, source}});
	}
	const index = await state.library.pAdd(book, type.prop, ent);
	closeEntry();
	await pOpenEntry(book, type, index);
	toast(`Copied "${ent.name}" to ${book.name}.`);
	return true;
}

const pCopyRow = row => pTry("Can't copy this", async () => {
	if (row.type.hasParts) throw new FormError(`A ${row.type.label.toLowerCase()} can't be copied yet: its features have to come along, which needs the ${row.type.label.toLowerCase()} editor.`);
	if (!await pLeave()) return;
	const full = await state.database.pGetFull(row);
	await pCopy({...row, ent: full}, full);
});

const pDuplicate = () => pTry("Can't duplicate this", async () => {
	const {book, type, index} = state.open;
	if (!await pLeave()) return;
	closeEntry();
	await pOpenEntry(book, type, await state.library.pDuplicate(book, type.prop, index));
});

const pRemove = () => pTry("Can't delete this", async () => {
	const {book, type, index, saved} = state.open;
	const copies = type.canCopy ? state.library.findCopies(type.prop, saved.name, saved.source ?? book.id) : [];
	const warning = copies.length ? ` ${copies.map(it => it.ent.name).slice(0, 5).join(", ")}${copies.length > 5 ? "..." : ""} will stop working on the site, because ${copies.length === 1 ? "it is" : "they are"} based on it.` : "";
	if (!await pConfirm({title: `Delete "${saved.name}"?`, text: `It is removed from ${book.name}.${warning}`, yes: "Delete", isDanger: true})) return;
	await state.library.pRemove(book, type.prop, index);
	closeEntry();
	state.list.draw();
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

const copySection = section => pTry("Can't copy this section", async () => {
	const {open} = state;
	const picked = await pPickSource(getContext(), section);
	if (!picked) return;
	const undo = open.takeSection(section, picked.full);
	redrawForm();
	toast(`${section.title}: copied from ${picked.row.name}.`, ["Undo", () => { undo(); redrawForm(); }]);
});

const resetSection = section => pTry("Can't undo this", async () => {
	await state.open.pResetSection(section);
	redrawForm();
});

// ----- Drawing -----

const ui = {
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
			state.list.el,
			ui.entry,
			h("aside", {class: "preview", ariaLabel: "Preview"}, h("div", {class: "preview-head"}, h("span", {class: "label"}, "On the site"), ui.previewNote), site.frame),
			h("div", {class: "shade", onclick: () => document.body.classList.remove("is-list-open", "is-preview-toggled")}),
		),
	);
	state.list.draw();
	drawEntry();
}

const head = h("header", {class: "entry-head"});

function drawHead () {
	const {type, book, saved, stored, isJson, problem} = state.open;
	const base = getBase(stored);
	const where = book ? book.name : state.database.getSource(saved.source).name;
	head.replaceChildren(
		h("div", {class: "entry-title"},
			h("span", {class: "label"}, `${type.label} · ${where}`),
			h("h1", {}, type.displayName(saved)),
			!book && h("p", {class: "hint"}, "Official, so it can't be changed here. You can edit it and save your version in one of your books."),
			base && h("p", {class: "hint"}, `Based on ${base.name} (${base.source}). Only what you change is saved, so later changes to ${base.name} show up here too.`),
			problem && h("p", {class: "hint"}, `The form can't show this entry: ${problem}`),
		),
		h("div", {class: "buttons"},
			menuButton(icon("more"), () => [
				[isJson ? "Edit as a form" : "Edit as JSON", pSwitchJson],
				["Undo all changes", pRevert],
				null,
				...(book ? [["Duplicate", pDuplicate], ["Copy to a book...", () => pCopyRow({type, book, ent: state.open.saved, source: saved.source ?? book.id})], ["Delete", pRemove, {isDanger: true}]] : []),
			], {class: "icon-button", title: "More", ariaLabel: "More"}),
			h("button", {type: "button", class: `button main${book ? " save-button" : ""}`, title: "Ctrl+S", onclick: pSave}, book ? "Save" : "Save to my book..."),
		),
	);
}

const onChange = () => {
	updateDirty();
	updatePreview();
};
/** What the form knows about its surroundings, see widgets.js. */
const getContext = () => ({type: state.open.type, form: state.open.form, database: state.database, preview, copySection, resetSection});

function drawEntry () {
	const {open} = state;
	document.body.classList.toggle("has-preview", !!open);
	if (!open) {
		ui.entry.replaceChildren(h("div", {class: "empty"}, h("p", {}, "Choose an entry on the left, or add one with \"New\".")));
		return;
	}
	drawHead();
	ui.entry.replaceChildren(head, open.isJson
		? h("textarea", {class: "json", spellcheck: false, ariaLabel: "JSON", value: open.json, oninput: evt => { open.json = evt.target.value; onChange(); }})
		: drawForm(getContext(), onChange));
	ui.entry.scrollTop = 0;
	updateDirty();
	updatePreview(0);
}

/** Draw the form again after its content was replaced, without moving. */
function redrawForm () {
	const {scrollTop} = ui.entry;
	drawEntry();
	ui.entry.scrollTop = scrollTop;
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
	const book = library.books.find(it => it.id === localStorage.getItem("faleria-editor-book")) ?? library.books[0];
	const database = new Database(library, site.pWindow);
	const list = new List(database, book, {
		pOpen: pOpenRow,
		pCopy: pCopyRow,
		pNew,
		onBook: it => {
			state.book = it;
			localStorage.setItem("faleria-editor-book", it.id);
		},
		isOpen: ({type, book, index, ent}) => state.open?.type === type && (book ? state.open.book === book && state.open.index === index : !state.open.book && state.open.saved.name === ent.name && state.open.saved.source === ent.source),
	});
	Object.assign(state, {library, database, list, book});
	drawApp();
	if (errors.length) await pTell("Some books couldn't be read", errors.join("\n"));
}

pMain();
