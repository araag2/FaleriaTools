import {ChangedOnDiskError, pStart} from "./store.js";
import {Database} from "./database.js";
import {Entry} from "./entry.js";
import {FormError, isSame} from "./fields.js";
import {Hiding} from "./hiding.js";
import {Library} from "./books.js";
import {List} from "./list.js";
import {Preview} from "./preview-pane.js";
import {Sources} from "./sources.js";
import {describeEntries, pAskImport} from "./import.js";
import {drawForm} from "./widgets.js";
import {getBase} from "./copies.js";
import {getBookActions} from "./book-actions.js";
import {getType} from "./types/index.js";
import {h, icon, iconButton, logError, menuButton, pAsk, pConfirm, pTell, toast} from "../shared/dom.js";
import {pAskBook, pAskCopy, pPickSource} from "./pickers.js";
import {themeButton} from "../shared/theme.js";

/** The window: tabs, list, form and preview, and everything the user can do with books and entries. */

const TABS = [["books", "Books"], ["sources", "Sources"]];

const state = {
	library: null,
	database: null,
	list: null,
	sources: null,
	hiding: null,
	tab: "books",
	book: null, // the custom book used last
	open: null, // the entry being edited, see entry.js
	peek: null, // a row to show in the preview for a moment instead
};

const sitePreview = new Preview();

// ----- Preview -----

const updatePreview = delay => sitePreview.update(async () => {
	const {open, peek, database} = state;
	if (!open && !peek) return null;
	const {type} = peek ?? open;
	const full = peek ? await database.pResolve(type.prop, peek.ent) : await open.pGetFull();
	return {
		prop: type.prop,
		ent: await type.pGetPreview?.(full, database) ?? full,
		properties: state.library.books.flatMap(it => it.data.itemProperty ?? []),
		note: peek?.name,
	};
}, delay);

/** Show another entry in the preview, until this is called with null. */
function preview (row) {
	state.peek = row;
	document.body.classList.toggle("has-preview", !!row || !!state.open);
	updatePreview(0);
}

/** Draw everything again that shows what is hidden, or the names and colors of books. */
function refresh () {
	state.list.drawTop();
	state.list.draw();
	if (state.tab === "sources") state.sources.draw();
	if (state.open) drawHead();
}

/** After a book got another color. */
async function pUpdateColors () {
	const {library} = state;
	const own = library.books.filter(it => it.color).map(it => [it.id, it.color]);
	(await sitePreview.pWindow).setColors(JSON.stringify({...library.config.colors, ...Object.fromEntries(own)}));
	refresh();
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
	await Promise.all([state.library.config.pLoad(), ...state.library.books.map(book => state.library.pReload(book))]);
	const {open} = state;
	if (open?.book) {
		const index = open.book.find(open.type.prop, open.saved);
		if (index < 0) closeEntry();
		else Object.assign(open, {index, saved: open.book.getEntry(open.type, index)});
	}
	refresh();
	updateDirty();
}

/** Ask what to do with unsaved changes. False if the user wants to stay. */
async function pLeave () {
	if (!state.open || !await state.open.pIsChanged()) return true;
	const answer = await pAsk({
		title: `Save changes to "${state.open.type.displayName(state.open.saved)}"?`,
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
const pOpenEntry = (book, type, index) => pOpenRow({type, book, index, ent: book.getEntry(type, index)});

function closeEntry () {
	state.open = null;
	drawEntry();
}

const pSave = () => pTry("Can't save", async () => {
	const {open} = state;
	if (!open) return false;
	document.activeElement?.dispatchEvent(new Event("commit")); // half-typed values of a list
	if (!open.book) return pCopy({type: open.type, ent: open.saved, source: open.type.getSource(open.saved)}, await open.pGetFull());
	const before = open.saved;
	let moved = 0;
	const saved = await open.pSave(async ent => {
		const result = await state.library.pSaveEntry(open.book, open.type.prop, open.index, ent, pConfirm);
		moved = result?.moved;
		return result?.ent;
	});
	if (!saved) return false;
	const updated = await pUpdateVersions(open, before);
	state.list.draw();
	drawHead();
	updateDirty();
	const more = [updated && ` Its versions are up to date too.`, moved && ` ${moved === 1 ? "1 other entry uses" : `${moved} other entries use`} the new name.`];
	toast(`Saved "${open.type.displayName(saved)}".${more.filter(Boolean).join("")}`);
	return true;
});

/** After an item changed: offer to change its "+1" versions as well. Gives how many were. */
async function pUpdateVersions ({type, book, saved}, before) {
	const outdated = type.versions?.getOutdated(book, before, saved) ?? [];
	if (!outdated.length || !await pConfirm({
		title: "Update its versions too?",
		text: `${outdated.map(({index}) => `"${book.data[type.prop][index].name}"`).join(", ")} ${outdated.length > 1 ? "were" : "was"} made from this item. Updating makes them like it again, with their own bonus and rarity. Anything you changed only there is lost.`,
		yes: "Update them",
	})) return 0;
	for (const {index, ent} of outdated) await state.library.pSaveEntry(book, type.prop, index, ent, pConfirm);
	return outdated.length;
}

/** Add an entry to a book and open it. */
const pAdd = (book, type, ent) => pTry("Can't create this", async () => {
	if (!await pLeave()) return;
	closeEntry();
	await pOpenEntry(book, type, await state.library.pAdd(book, type.prop, book.withUniqueName(type.prop, ent)));
	ui.entry.querySelector(".form input")?.select();
});

/** Make sure that there is a book of the user's own to put something in. */
const pNeedBook = async () => state.library.books.length > 0 || !!await books.pCreate();

const pNew = async type => {
	if (!await pNeedBook()) return;
	const book = state.list.scope === state.book ? state.book : await pAskBook({library: state.library, book: state.book, title: `New ${type.label.toLowerCase()}`});
	if (book) await pAdd(book, type, await type.pCreate(book, state.database));
};

/** Put a copy of a row's entry in a book the user picks, and open it. `full` is the entry as the copy should be. */
async function pCopy (row, full) {
	if (!await pNeedBook()) return false;
	const {type, book: from, ent: original, source} = row;
	const canHide = !from && type.canHide && !state.hiding.why(row);
	const answer = await pAskCopy({library: state.library, book: state.book, name: type.displayName(full), canBase: type.canCopy, canHide});
	if (!answer) return false;
	const {book, isBased, isHiding} = answer;
	let ent = book.withUniqueName(type.prop, type.toOwn(full, book.id));
	if (isBased) {
		if (!from && isSame(ent.fluff, original.fluff)) delete ent.fluff; // the site keeps official lore elsewhere
		ent = await state.database.pMakeCopy(type.prop, ent, {name: ent.name, source: book.id, _copy: {name: original.name, source}});
	}
	const index = await state.library.pAdd(book, type.prop, ent);
	if (isHiding) await state.library.config.pSetEntries(await state.database.pGetHideRows(row), true);
	closeEntry();
	if (state.list.scope !== null && state.list.scope !== book) state.list.setScope(book);
	await pOpenEntry(book, type, index);
	toast(`Copied "${type.displayName(ent)}" to ${book.name}.${isHiding ? " The original is hidden on the site." : ""}${type.prop === "class" ? " Its subclasses stay with the original: copy the ones you want too." : ""}`);
	return true;
}

const pCopyRow = row => pTry("Can't copy this", async () => {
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
	const users = state.library.findUsers(type, {...saved, source: saved.source ?? book.id}).filter(it => it.ent.name !== saved.name);
	const names = users.slice(0, 5).map(it => it.type.displayName(it.ent)).join(", ");
	const warning = users.length ? ` ${names}${users.length > 5 ? ` and ${users.length - 5} more` : ""} still ${users.length === 1 ? "refers" : "refer"} to it, and won't work right without it.` : "";
	if (!await pConfirm({title: `Delete "${type.displayName(saved)}"?`, text: `It is removed from ${book.name}${type.parts ? " with all its features" : ""}.${warning}`, yes: "Delete", isDanger: true})) return;
	await state.library.pRemove(book, type.prop, index);
	closeEntry();
	state.list.draw();
	toast(`Deleted "${type.displayName(saved)}".`);
});

const pImport = () => pTry("Can't import this", async () => {
	if (!await pLeave() || !await pNeedBook()) return;
	const answer = await pAskImport({library: state.library, book: state.book});
	if (!answer) return;
	const {book, entries, onClash} = answer;
	const {added, replaced, skipped} = await state.library.pImport(book, entries, onClash);
	closeEntry();
	state.list.setScope(book);
	const parts = [added && `${added} new`, replaced && `${replaced} replaced`, skipped && `${skipped} skipped`].filter(Boolean);
	toast(`Imported ${describeEntries(entries.map(it => it.type))} into ${book.name}: ${parts.join(", ")}.`);
	if (entries.length === 1 && !skipped) await pOpenEntry(book, entries[0].type, book.data[entries[0].type.prop].length - 1);
});

const pSetHidden = (rows, isHidden) => pTry("Can't change this", () => state.hiding.pSetEntries(rows, isHidden));

const books = getBookActions(state, {pTry, refresh, pUpdateColors, openTab, closeEntry, pImport});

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
	tabs: h("div", {class: "tabs", role: "tablist"}),
	panes: h("div", {class: "panes"}),
	entry: h("main", {class: "entry"}),
};

function drawApp () {
	const toggle = name => () => document.body.classList.toggle(name);
	document.body.replaceChildren(
		h("header", {class: "top"},
			iconButton("list", "Show the list", toggle("is-list-open"), {class: "icon-button only-small"}),
			h("span", {class: "brand"}, "Faleria"),
			ui.tabs,
			themeButton(() => sitePreview.setTheme()),
			iconButton("pane", "Show or hide the preview", toggle("is-preview-toggled"), {class: "icon-button only-books"}),
		),
		ui.panes,
		state.sources.el,
	);
	ui.panes.append(
		state.list.el,
		ui.entry,
		sitePreview.el,
		h("div", {class: "shade", onclick: () => document.body.classList.remove("is-list-open", "is-preview-toggled")}),
	);
	state.list.draw();
	drawEntry();
	openTab(location.hash.slice(1));
}

/** Show a tab. It is in the address too, so that a link or shortcut can open it. */
function openTab (id) {
	state.tab = TABS.some(([it]) => it === id) ? id : TABS[0][0];
	history.replaceState(null, "", `#${state.tab}`);
	ui.tabs.replaceChildren(...TABS.map(([it, label]) => h("button", {type: "button", role: "tab", ariaSelected: String(it === state.tab), onclick: () => openTab(it)}, label)));
	document.body.dataset.tab = state.tab;
	ui.panes.hidden = state.tab !== "books";
	state.sources.el.hidden = state.tab !== "sources";
	if (state.tab === "sources") state.sources.draw();
}

const head = h("header", {class: "entry-head"});

function drawHead () {
	const {type, book, saved, stored, isJson, problem} = state.open;
	const base = getBase(stored);
	const row = {type, book, ent: saved, source: type.getSource(saved) ?? book?.id, name: type.displayName(saved)};
	const where = state.database.getSource(row.source).name;
	const why = state.hiding.why(row);
	const setHidden = isHidden => () => pSetHidden([row], isHidden);
	head.replaceChildren(
		h("div", {class: "entry-title"},
			h("span", {class: "label"}, `${type.label} · ${where}`),
			h("h1", {}, type.displayName(saved)),
			!book && h("p", {class: "hint"}, "Official, so it can't be changed here. You can edit it and save your version in one of your books."),
			base && h("p", {class: "hint"}, `Based on ${base.name} (${base.source}). Only what you change is saved, so later changes to ${base.name} show up here too.`),
			problem && h("p", {class: "hint"}, `The form can't show this entry: ${problem}`),
			why && h("p", {class: "hidden-note"}, icon("hidden"), h("span", {}, why === "book" ? "Not on the site: the whole book is hidden." : "Hidden on the site."), h("button", {type: "button", class: "text-button", onclick: setHidden(false)}, why === "book" ? "Show the book..." : "Show it")),
		),
		h("div", {class: "buttons"},
			menuButton(icon("more"), () => [
				[isJson ? "Edit as a form" : "Edit as JSON", pSwitchJson],
				["Undo all changes", pRevert],
				type.canHide && !why && ["Hide on the site", setHidden(true)],
				book && null,
				book && ["Duplicate", pDuplicate],
				book && ["Copy to a book...", () => pCopyRow(row)],
				book && null,
				book && ["Delete...", pRemove, {isDanger: true}],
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
const getContext = () => ({type: state.open.type, form: state.open.form, database: state.database, preview, copySection, resetSection, versions: getVersions()});

/** The "+1" versions of the open item, for drawVersions in widgets.js. */
function getVersions () {
	const {type, book} = state.open;
	if (!type.versions || !book) return null;
	const list = () => type.versions.getVersions(book, state.open.saved);
	return {
		list,
		pAdd: num => pTry("Can't add this version", async () => {
			const {open} = state;
			if (await open.pIsChanged() && !await pSave()) return;
			const lower = list().filter(it => it.num < num).map(it => it.index);
			const ent = type.versions.makeVersion(open.saved, num);
			await state.library.pAdd(book, type.prop, ent, Math.max(open.index, ...lower) + 1);
			state.list.draw();
			toast(`Added "${ent.name}" to ${book.name}.`, ["Open it", () => pOpenEntry(book, type, book.find(type.prop, ent))]);
		}),
		pOpen: index => pOpenEntry(book, type, index),
	};
}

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
addEventListener("hashchange", () => openTab(location.hash.slice(1)));
addEventListener("beforeunload", evt => { if (document.body.classList.contains("is-dirty")) evt.preventDefault(); });

async function pMain () {
	if (!await pStart()) {
		document.body.replaceChildren(h("div", {class: "empty"}, h("h1", {}, "Faleria Editor"), h("p", {}, "The editor runs on your own computer. In your copy of FaleriaTools, open the folder \"tools\" and double-click \"faleria-editor.bat\".")));
		return;
	}
	const {library, errors} = await Library.pLoad();
	const book = library.books.find(it => it.id === localStorage.getItem("faleria-editor-book")) ?? library.books[0];
	const database = new Database(library, sitePreview.pWindow);
	const hiding = new Hiding(database, refresh);
	const sources = new Sources(database, books);
	const list = new List(database, book, {
		pOpen: pOpenRow,
		pCopy: pCopyRow,
		pNew,
		pImport,
		pNewBook: books.pCreate,
		getBookMenu: books.getMenu,
		whyHidden: row => hiding.why(row),
		pSetHidden,
		pSetSectionHidden: (...args) => pTry("Can't change this", () => hiding.pSetSection(...args)),
		onBook: it => {
			state.book = it;
			localStorage.setItem("faleria-editor-book", it.id);
		},
		isOpen: ({type, book, index, ent, source}) => {
			const {open} = state;
			if (open?.type !== type || open.book !== book) return false;
			return book ? open.index === index : type.getSource(open.saved) === source && ["name", ...type.scope].every(k => open.saved[k] === ent[k]);
		},
	});
	Object.assign(state, {library, database, list, sources, hiding, book});
	drawApp();
	if (errors.length) await pTell("Some books couldn't be read", errors.join("\n"));
}

pMain();
