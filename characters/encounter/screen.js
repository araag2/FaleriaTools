import {closeRoll, drawResult, endPicking, isPicking, rollText, togglePicking} from "./result.js";
import {endFight, reset} from "./end.js";
import {isTouched, nextTurn, previousTurn, upNext} from "../model/encounter/turns.js";
import {fill, glyph, keepPlace} from "../view.js";
import {h, icon, iconButton, menuButton, toast} from "../../tools/shared/dom.js";
import {isLogOpen, layout, makeHandle, openLog, phone, setLayout, usual, wide} from "./layout.js";
import {pAddParty, showParty} from "./party.js";
import {listenToKeys} from "./keys.js";
import {makeCover} from "../back.js";
import {makeLog} from "./log.js";
import {makeOrder} from "./order.js";
import {makeStage} from "./stage.js";
import {react} from "./reaction.js";
import {showAdd} from "./add.js";
import {showEncounterGuide} from "./guide.js";
import {showInitiative} from "./initiative.js";
import {sharing, sharingButton, showSharing} from "./sharing.js";
import {themeButton} from "../../tools/shared/theme.js";
import {tokenOf} from "./token.js";

/** One screen to prepare a fight and to run it: the order of turns on the left, stat blocks in the middle, the log on the right, and the last roll at the bottom. */

/** On to the next turn, or back to the one before. The stat blocks stay: the DM reads those of others in between. */
function go (session, turn) {
	if (!session.encounter.combat) return;
	Object.assign(session.ui, {roll: null, mode: null});
	let news;
	session.change(it => { news = turn(it, session.table); });
	if (news.length) toast(news.join(" "));
}

const button = (key, content, onclick, props = {}) => h("button", {"type": "button", "class": "button", "data-key": key, onclick, ...props}, content);

const showCurrent = session => { if (session.table.current) session.open(session.table.current.id); };

function drawTurns (session) {
	const {encounter: {combat}, table, table: {fighters, current}} = session;
	if (combat) {
		const next = upNext(table);
		return [
			h("button", {"type": "button", "class": `turns-now is-${current?.side}`, "title": "Show whose turn it is (S)", "data-key": "turns/show", "onclick": () => showCurrent(session)},
				!!current && tokenOf(current, "turn"),
				h("span", {class: "turns-who"},
					h("small", {}, `Round ${combat.round}`, !!next && ` · next: ${next.name}`),
					h("strong", {}, current?.name),
				),
			),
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
		h("button", {type: "button", class: "big-option", onclick: () => pAddParty(session)}, glyph("users"), h("strong", {}, "Add your party"), h("span", {}, "Typed in once, or from the files of your players, for all your encounters.")),
		h("button", {type: "button", class: "big-option", onclick: () => showAdd(session)}, glyph("dragon"), h("strong", {}, "Add monsters"), h("span", {}, "From all the books, or your own.")),
	),
);

/** The line next to a column. `side` is 1 if the column gets wider by dragging it to the right. */
function columnLine (session, screen, column, side) {
	const name = `--${column}`;
	return makeHandle(column === "order" ? "Width of the list" : "Width of the log", {
		start: () => screen.querySelector(column === "order" ? ".turns" : ".fight-log").offsetWidth,
		move: (width, by) => {
			const {offsetWidth} = screen;
			setLayout({[column]: Math.max(240, Math.min(offsetWidth * 0.6, width + by * side)) / offsetWidth});
			screen.style.setProperty(name, `${layout[column] * 100}%`);
		},
		end: () => {},
		reset: () => { setLayout({[column]: usual[column]}); session.show(); },
	});
}

/** Gives the function that draws it again after a change. */
export function showEncounter (root, session, {go: goTo}) {
	const name = h("input", {type: "text", class: "name-input", placeholder: "Name this encounter", ariaLabel: "Name", maxLength: 80, oninput: () => session.change(it => { it.name = name.value; }, {key: "name"})});
	const undo = iconButton("undo", "Undo (Ctrl+Z)", () => session.undo());
	const toggleLog = (is = !isLogOpen()) => {
		openLog(is);
		session.show();
	};
	const logButton = h("button", {type: "button", class: "icon-button log-button", title: "Log and dice (L)", ariaLabel: "Log and dice", onclick: () => toggleLog()}, glyph("scroll"));
	const share = sharingButton(session);
	const turns = h("section", {class: "turns"});
	const order = makeOrder(session);
	const stage = makeStage(session);
	const log = makeLog(session);
	const result = h("section", {class: "result", ariaLabel: "The last roll"});
	const parts = h("main", {class: "encounter-parts"});
	const screen = h("div", {class: "encounter"},
		h("header", {class: "bar"},
			iconButton("back", "Your encounters", () => goTo("encounters")),
			name,
			undo,
			share.el,
			logButton,
			themeButton(),
			menuButton(icon("more"), () => [
				["Add monsters", () => showAdd(session)],
				["Add your party", () => pAddParty(session)],
				["Edit your party", () => showParty(session)],
				null,
				!!session.encounter.combat && ["End the fight", () => endFight(session)],
				isTouched(session.encounter) && ["Reset the fight", () => reset(session)],
				["Share with players", () => showSharing(session)],
				["Export as a file", () => session.store.pExport(session.encounter.id)],
				["How it works, and keys", showEncounterGuide],
			], {class: "icon-button", title: "More", ariaLabel: "More"}),
		),
		parts,
	);
	const lines = [columnLine(session, screen, "order", 1), columnLine(session, screen, "log", -1)];
	const toList = () => {
		session.ui.isOpen = false;
		session.show();
	};
	// On a phone they cover the list
	const coverFighter = makeCover(toList);
	const coverLog = makeCover(() => toggleLog(false));

	let turnWas = null;
	const draw = ({isTyping = false} = {}) => {
		session.endOffer();
		sharing.show(session);
		share.draw();
		undo.disabled = !session.canUndo;
		if (name !== document.activeElement) name.value = session.encounter.name;
		const {table: {current}, encounter: {fighters, combat}, ui} = session;
		// What is typed in stays as it is
		if (isTyping && screen.contains(document.activeElement)) {
			return keepPlace(parts, () => {
				order.draw();
				stage.draw({isTyping});
			});
		}
		const isLogShown = isLogOpen();
		coverFighter(phone.matches && ui.isOpen);
		coverLog(phone.matches && isLogShown);
		screen.classList.toggle("is-empty", !fighters.length);
		screen.classList.toggle("has-fighter", ui.isOpen);
		screen.classList.toggle("has-log", isLogShown);
		for (const column of ["order", "log"]) screen.style.setProperty(`--${column}`, `${layout[column] * 100}%`);
		logButton.ariaPressed = `${isLogShown}`;
		const strip = drawResult(session);
		let news;
		// All in one go: the browser then lays out the page only once
		keepPlace(parts, () => {
			if (!fighters.length) return fill(parts, drawEmpty(session));
			fill(turns, drawTurns(session));
			order.draw();
			news = stage.draw();
			if (isLogShown) log.draw();
			fill(result, strip);
			result.hidden = !strip;
			if (!order.el.isConnected) fill(parts, turns, order.el, lines[0], stage.el, lines[1], log.el, result);
		});
		if (!fighters.length) return;
		stage.settle(news);
		if (isLogShown) log.scroll();
		const turnNow = combat && `${combat.round}/${current?.id}`;
		if (turnNow && turnNow !== turnWas) order.el.querySelector(".is-current")?.scrollIntoView({block: "nearest"});
		turnWas = turnNow;
	};

	listenToKeys(screen, {
		"n": () => go(session, nextTurn),
		"p": () => go(session, previousTurn),
		"t": () => togglePicking(session),
		"s": () => showCurrent(session),
		"r": () => { if (session.shown) react(session, session.shown); },
		"e": () => screen.querySelector(`[data-fighter="${session.shown?.id}"] .add-effect`)?.click(),
		"l": () => toggleLog(),
		"d": () => { toggleLog(true); log.focus(); },
		"ctrl+z": () => session.undo(),
		"Escape": () => {
			if (isPicking(session)) endPicking(session);
			else if (session.ui.roll) closeRoll(session);
			else if (session.ui.isOpen) toList();
		},
	});
	screen.addEventListener("textroll", evt => {
		evt.preventDefault();
		rollText(session, evt.detail, evt.target);
	});
	// Other parts fit when the window gets larger or smaller
	const controller = new AbortController();
	for (const it of [phone, wide]) it.addEventListener("change", () => screen.isConnected ? draw() : controller.abort(), {signal: controller.signal});
	sharing.onChange = () => { if (screen.isConnected) session.show(); };
	root.replaceChildren(screen);
	draw();
	scrollTo(0, 0);
	return draw;
}
