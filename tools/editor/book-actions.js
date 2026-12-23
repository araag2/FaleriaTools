import {describeEntries} from "./import.js";
import {getType} from "./types/index.js";
import {pAskBookDetails} from "./book-details.js";
import {pConfirm, toast} from "../shared/dom.js";

/**
 * What the user can do with whole books, in the list's menus and in the "Sources" tab.
 * @param state see app.js
 * @param app
 *  pTry(title, fn)    run something, and explain it if it fails
 *  refresh()          draw everything again that shows books
 *  pUpdateColors()    the same, after a book got another color
 *  openTab(id), closeEntry(), pImport()
 */
export function getBookActions (state, {pTry, refresh, pUpdateColors, openTab, closeEntry, pImport}) {
	/** Show a book's entries: a custom book, or the ID of an official one. */
	const open = book => {
		openTab("books");
		document.body.classList.add("is-list-open");
		state.list.setScope(book);
	};

	/** Make a book. Gives it, or nothing if the user changes their mind. */
	const pCreate = () => pTry("Can't make this book", async () => {
		const answer = await pAskBookDetails(state);
		if (!answer) return;
		const {library, list} = state;
		const book = await library.pCreate(answer.id, answer.details);
		if (answer.isTagged) await library.config.pSetTagged(book.id, true);
		state.book = book;
		if (state.tab === "books") list.setScope(book);
		await pUpdateColors();
		toast(`Created ${book.name}. Fill it with "New", or by copying what is there already.`, state.tab === "sources" ? ["Open it", () => open(book)] : null);
		return book;
	});

	const pEdit = book => pTry("Can't save this", async () => {
		const answer = await pAskBookDetails(state, book);
		if (!answer) return;
		await state.library.pSetDetails(book, answer.details);
		await state.library.config.pSetTagged(book.id, answer.isTagged);
		await pUpdateColors();
		toast(`Saved the details of ${book.name}.`);
	});

	const pDelete = book => pTry("Can't delete this book", async () => {
		const {library} = state;
		const types = book.props.flatMap(prop => book.getEntries(getType(prop)).map(() => getType(prop)));
		const dependents = library.findDependents(book);
		const names = dependents.slice(0, 5).map(it => `"${it.type.displayName(it.ent)}" (${it.book.name})`).join(", ");
		const content = types.length ? `Everything in it is deleted too: ${describeEntries(types)}. This can't be undone here.` : "It is empty.";
		const warning = dependents.length ? `\n\n${names}${dependents.length > 5 ? ` and ${dependents.length - 5} more` : ""} won't work right without it.` : "";
		if (!await pConfirm({title: `Delete ${book.name}?`, text: `${content}${warning}`, yes: "Delete the book", isDanger: true})) return;
		if (state.open?.book === book) closeEntry();
		await library.pDelete(book);
		if (state.book === book) state.book = library.books[0] ?? null;
		if (state.list.scope === book) state.list.setScope(state.book);
		refresh();
		toast(`Deleted ${book.name}.`);
	});

	/** Hide or show whole books on the site. Gives false if the user changes their mind. */
	const pSetHidden = (ids, isHidden) => pTry("Can't change this", async () => {
		if (isHidden && !await state.hiding.pConfirmHide(ids)) return false;
		const {config} = state.library;
		const undo = await config.pSetBooks(ids, isHidden);
		if (ids.length > 1) {
			refresh();
			toast(`${ids.length} books are ${isHidden ? "hidden" : "shown"} on the site.`, ["Undo", async () => { await config.pChange(undo); refresh(); }]);
		} else state.list.drawTop(); // the switch itself shows it already
		return true;
	});

	const pSetTagged = (id, isTagged) => pTry("Can't change this", () => state.library.config.pSetTagged(id, isTagged));

	/** `book` is a custom book, or the ID of an official one, which gets the site's own color back with null. */
	const pSetColor = (book, color) => pTry("Can't save this color", async () => {
		if (typeof book === "object") await state.library.pSetColor(book, color);
		else await state.library.config.pSetColor(book, color === state.database.getDefaultColor(book) ? null : color);
		await pUpdateColors();
	});

	/** What can be done with the book that the list shows, as menu items. */
	const getMenu = scope => {
		const isOwn = typeof scope === "object";
		const id = isOwn ? scope.id : scope;
		const isHidden = state.library.config.isBookHidden(id);
		return [
			isOwn && ["Details...", () => pEdit(scope)],
			isOwn && ["Import...", pImport],
			[isHidden ? "Show on the site" : "Hide on the site", () => pTry("Can't change this", () => state.hiding.pSetBook(id, !isHidden))],
			isOwn && null,
			isOwn && ["Delete this book...", () => pDelete(scope), {isDanger: true}],
		];
	};

	return {open, pCreate, pEdit, pDelete, pSetHidden, pSetTagged, pSetColor, getMenu};
}
