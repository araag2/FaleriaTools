import {h, logError} from "../tools/shared/dom.js";
import {Books} from "./books.js";
import {showCreator} from "./creator/creator.js";
import {showLevelUp} from "./creator/level-up.js";
import {followLinks, refreshDetails} from "./details.js";
import {keepOnDevice} from "./install.js";
import {pShowList} from "./list.js";
import {paint} from "./looks.js";
import {newCharacter} from "./model/character.js";
import {rollTextDice} from "./rolls.js";
import {CharacterSession} from "./session.js";
import {showSheet} from "./sheet/sheet.js";
import {Store} from "./store.js";

/**
 * The character app. The address says what is shown: nothing for the list, #<id> for a sheet, #<id>/create/<step> for the creator, and #<id>/level to level up.
 */

const root = document.body;
const store = new Store("character");
const books = new Books();
const pBooks = books.pLoad();
/** The open character. */
let session = null;

const go = (...parts) => { location.hash = parts.filter(Boolean).join("/"); };

async function pShow () {
	const [id, view, step] = location.hash.slice(1).split("/");
	if (!id) {
		session = null;
		paint(root, "");
		return pShowList(root, {store, open: go});
	}
	if (session?.character.id !== id) {
		root.replaceChildren(h("div", {class: "loading"}, h("span", {class: "spinner"}), "Opening the books..."));
		const [character] = await Promise.all([store.pLoad(id), pBooks]);
		if (!character && view !== "create") return go();
		if (location.hash.slice(1).split("/")[0] !== id) return; // the user went elsewhere meanwhile
		session = new CharacterSession(character ?? {...newCharacter(), id, levels: [{class: null}]}, {books, store});
	}
	const show = {create: showCreator, level: showLevelUp}[view] ?? showSheet;
	const draw = show(root, session, {step, go, id});
	const paintAll = () => paint(root, session.character.layout?.color);
	session.onChange = how => { paintAll(); draw(how); refreshDetails(how); };
	paintAll();
	document.title = `${session.character.name || "New character"} · Faleria Characters`;
}

async function pStart () {
	followLinks();
	rollTextDice();
	addEventListener("hashchange", () => pShow().catch(onError));
	await pShow();
	await pBooks;
	// The larger lists come later, so that the app opens at once
	await books.pLoad("spell", "item");
	session?.refresh();
	session?.onChange({isTyping: false});
	keepOnDevice(books);
}

function onError (e) {
	root.replaceChildren(h("div", {class: "loading"}, h("p", {}, "Something went wrong. Reload the page to try again; your characters are safe."), h("button", {type: "button", class: "button main", onclick: () => location.reload()}, "Reload")));
	logError(e);
}

pStart().catch(onError);
