import {h, logError} from "../tools/shared/dom.js";
import {Books} from "./books.js";
import {CharacterSession} from "./session.js";
import {Store} from "./store.js";
import {followLinks, refreshDetails} from "./details.js";
import {keepOnDevice} from "./install.js";
import {leave} from "./back.js";
import {newCharacter} from "./model/character.js";
import {pLoadEncounter} from "./encounter/session.js";
import {pShowEncounters} from "./encounter/home.js";
import {pShowList} from "./list.js";
import {sharing} from "./encounter/sharing.js";
import {showTable} from "./encounter/table.js";
import {paint} from "./looks.js";
import {keepRollsOf, rollTextDice} from "./rolls.js";
import {endTour, refreshTour} from "./tour.js";
import {showCreator} from "./creator/creator.js";
import {showEncounter} from "./encounter/screen.js";
import {showLevelUp} from "./creator/level-up.js";
import {showSheet} from "./sheet/sheet.js";
import {UNIT_PICKED} from "../tools/shared/weight.js";

/**
 * The app for characters and encounters. The address says what is shown:
 *   nothing for the list of characters, #<id> for a sheet, #<id>/create/<step> for the creator, and #<id>/level to level up
 *   #encounters for their list, and #encounter/<id> for one
 *   #table/<code> for what the DM shares with the players
 * Players get the link without anything, and the DM the one to the encounters.
 */

const root = document.body;
const stores = {character: new Store("character"), encounter: new Store("encounter"), party: new Store("party")};
const books = new Books();
/** The books that everything needs, and then the larger lists, so that the app opens at once. What the DM shares needs none of it. */
let pBooks = null;
let pRest = null;
/** The file that is open. */
let session = null;
/** Stops listening to what the DM shares. */
let leaveTable = () => {};

const go = (...parts) => leave(() => { location.hash = parts.filter(Boolean).join("/"); });

/** Open a file, unless it already is: `pMake` gives its session, or null if it is gone. False if there is nothing to show then. */
async function pOpen (id, pMake) {
	if (session?.file.id === id) return true;
	const {hash} = location;
	root.replaceChildren(h("div", {class: "loading"}, h("span", {class: "spinner"}), "Opening the books..."));
	const made = await pMake();
	if (location.hash !== hash) return false; // the user went elsewhere meanwhile
	session = made;
	if (!made) go();
	return !!made;
}

async function pShowCharacter (id, view, step) {
	const isOpen = await pOpen(id, async () => {
		const [character] = await Promise.all([stores.character.pLoad(id), pBooks]);
		return character || view === "create" ? new CharacterSession(character ?? {...newCharacter(), id, levels: [{class: null}]}, {books, store: stores.character}) : null;
	});
	if (!isOpen) return;
	keepRollsOf(id);
	const show = {create: showCreator, level: showLevelUp}[view] ?? showSheet;
	const draw = show(root, session, {step, go, id});
	const paintAll = () => paint(root, session.character.layout?.color);
	session.onChange = how => { paintAll(); draw(how); refreshDetails(how); refreshTour(); };
	paintAll();
	document.title = `${session.character.name || "New character"} · Faleria Characters`;
}

async function pShowEncounter (id, view) {
	const isOpen = await pOpen(id, () => pLoadEncounter(id, {isNew: view === "new", books, pBooks, stores}));
	if (!isOpen) return;
	const draw = showEncounter(root, session, {go});
	paint(root, "");
	session.onChange = how => { draw(how); refreshDetails(how); };
	document.title = `${session.encounter.name || "Encounter"} · Faleria Encounters`;
}

async function pShow () {
	const [first, ...rest] = location.hash.slice(1).split("/");
	// Installed from the encounters, the app starts with those
	document.querySelector("link[rel=manifest]").href = `characters/${/^encounters?$/.test(first) ? "encounters" : "manifest"}.webmanifest`;
	endTour();
	leaveTable();
	leaveTable = () => {};
	if (first === "table") {
		session = null;
		paint(root, "");
		leaveTable = showTable(root, rest[0], {go});
		return;
	}
	pBooks ??= books.pLoad();
	await pShowPage(first, ...rest);
	await (pRest ??= pLoadRest());
}
async function pShowPage (first, ...rest) {
	if (first === "encounter") return pShowEncounter(...rest);
	if (first && first !== "encounters") return pShowCharacter(first, ...rest);
	session = null;
	paint(root, "");
	document.title = first ? "Faleria Encounters" : "Faleria Characters";
	return first ? pShowEncounters(root, {stores, books, pBooks, go}) : pShowList(root, {stores, go});
}
async function pLoadRest () {
	sharing.resume();
	await pBooks;
	await books.pLoad("spell", "item");
	session?.refresh();
	session?.show();
	keepOnDevice(books);
}

async function pStart () {
	followLinks();
	rollTextDice();
	addEventListener("hashchange", () => pShow().catch(onError));
	addEventListener(UNIT_PICKED, () => session?.show());
	await pShow();
}

function onError (e) {
	root.replaceChildren(h("div", {class: "loading"}, h("p", {}, "Something went wrong. Reload the page to try again; your characters and encounters are safe."), h("button", {type: "button", class: "button main", onclick: () => location.reload()}, "Reload")));
	logError(e);
}

pStart().catch(onError);
