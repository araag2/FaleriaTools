import {closeRoll, drawResult, endPicking, isPicking} from "./result.js";
import {endCombat, nextTurn, previousTurn} from "../model/encounter/turns.js";
import {fill, glyph, keepPlace} from "../view.js";
import {h, icon, iconButton, menuButton} from "../../tools/shared/dom.js";
import {pAddParty, showParty} from "./party.js";
import {drawFighter} from "./fighter.js";
import {listenToKeys} from "./keys.js";
import {makeOrder} from "./order.js";
import {showAdd} from "./add.js";
import {showInitiative} from "./initiative.js";
import {themeButton} from "../../tools/shared/theme.js";

/** One screen to prepare a fight and to run it: the order of turns on the left, a fighter on the right, and the last roll at the bottom. */

/** On to the next turn, or back to the one before. */
function go (session, turn) {
	if (!session.encounter.combat) return;
	Object.assign(session.ui, {shown: null, isOpen: false, roll: null, mode: null});
	session.change(it => turn(it, session.table));
}

const button = (key, content, onclick, props = {}) => h("button", {"type": "button", "class": "button", "data-key": key, onclick, ...props}, content);

function drawTurns (session) {
	const {encounter: {combat}, table: {fighters, current}} = session;
	if (combat) {
		return [
			h("div", {class: "turns-now"}, h("strong", {}, `Round ${combat.round}`), h("span", {class: "hint"}, current?.name)),
			iconButton("back", "Previous turn (P)", () => go(session, previousTurn), {"data-key": "turns/previous"}),
			button("turns/next", ["Next turn", h("kbd", {}, "N")], () => go(session, nextTurn), {class: "button main", title: "Next turn (N)"}),
		];
	}
	return [
		button("turns/monsters", [icon("add"), "Monsters"], () => showAdd(session)),
		button("turns/party", [icon("add"), "Party"], () => pAddParty(session)),
		button("turns/start", [glyph("swords"), "Start"], () => showInitiative(session), {class: "button main", title: "Roll initiative and start"}),
	];
}

const drawEmpty = session => h("div", {class: "encounter-empty"},
	h("h2", {}, "Who is in this fight?"),
	h("div", {class: "big-options"},
		h("button", {type: "button", class: "big-option", onclick: () => pAddParty(session)}, glyph("users"), h("strong", {}, "Add your party"), h("span", {}, "Names, armor class and hit points. Typed in once, for all your encounters.")),
		h("button", {type: "button", class: "big-option", onclick: () => showAdd(session)}, glyph("dragon"), h("strong", {}, "Add monsters"), h("span", {}, "From all the books, or your own.")),
	),
);

/** Gives the function that draws it again after a change. */
export function showEncounter (root, session, {go: goTo}) {
	const name = h("input", {type: "text", class: "name-input", placeholder: "Name this encounter", ariaLabel: "Name", maxLength: 80, oninput: () => session.change(it => { it.name = name.value; }, {key: "name"})});
	const undo = iconButton("undo", "Undo (Ctrl+Z)", () => session.undo());
	const turns = h("section", {class: "turns"});
	const order = makeOrder(session);
	const fighter = h("section", {"class": "fighter-pane", "data-scroll": "fighter"});
	const result = h("section", {class: "result", ariaLabel: "The last roll"});
	const parts = h("main", {class: "encounter-parts"});
	const screen = h("div", {class: "encounter"},
		h("header", {class: "bar"},
			iconButton("back", "Your encounters", () => goTo("encounters")),
			name,
			undo,
			themeButton(),
			menuButton(icon("more"), () => [
				["Add monsters", () => showAdd(session)],
				["Add your party", () => pAddParty(session)],
				["Edit your party", () => showParty(session)],
				null,
				session.encounter.combat && ["End the fight", () => {
					session.ui.roll = null;
					session.change(endCombat);
					session.offerUndo("The fight is over. Hit points stay as they are.");
				}],
				["Export as a file", () => session.store.pExport(session.encounter.id)],
			], {class: "icon-button", title: "More", ariaLabel: "More"}),
		),
		parts,
	);

	let was = {};
	const draw = ({isTyping = false} = {}) => {
		session.endOffer();
		undo.disabled = !session.canUndo;
		if (name !== document.activeElement) name.value = session.encounter.name;
		if (isTyping && screen.contains(document.activeElement)) return;
		const {table: {fighters, current}, encounter: {combat}, shown, ui} = session;
		screen.classList.toggle("is-empty", !fighters.length);
		screen.classList.toggle("has-fighter", ui.isOpen);
		const strip = drawResult(session);
		// All in one go: the browser then lays out the page only once
		keepPlace(parts, () => {
			if (!fighters.length) return fill(parts, drawEmpty(session));
			fill(turns, drawTurns(session));
			order.draw();
			fill(fighter, drawFighter(session));
			fill(result, strip);
			result.hidden = !strip;
			if (!order.el.isConnected) fill(parts, turns, order.el, fighter, result);
		});
		const now = {shown: shown?.id, turn: combat && `${combat.round}/${current?.id}`};
		if (now.shown !== was.shown) fighter.scrollTo(0, 0);
		if (now.turn && now.turn !== was.turn) order.el.querySelector(".is-current")?.scrollIntoView({block: "nearest"});
		was = now;
	};

	listenToKeys(screen, {
		"n": () => go(session, nextTurn),
		"p": () => go(session, previousTurn),
		"ctrl+z": () => session.undo(),
		"Escape": () => {
			if (isPicking(session)) endPicking(session);
			else if (session.ui.roll) closeRoll(session);
			else if (session.ui.isOpen) { session.ui.isOpen = false; session.show(); }
		},
	});
	root.replaceChildren(screen);
	draw();
	scrollTo(0, 0);
	return draw;
}
