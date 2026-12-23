import {SIGNS, VERDICTS, showOldRoll} from "./result.js";
import {damageOf, readDiceTyped, readHit, rollAgain, rollFor} from "../model/encounter/outcome.js";
import {glyph, makeRows} from "../view.js";
import {h, icon, iconButton, menuButton} from "../../tools/shared/dom.js";
import {logEvent, logRoll} from "../model/encounter/log.js";
import {ABILITY_NAMES} from "../model/rules.js";
import {openLog, wide} from "./layout.js";
import {symbol} from "../../tools/shared/symbols.js";

/** The log at the side: what was done in each turn, newest last. Below it, dice for anything, which are rolled right into it. */

const DICE = [4, 6, 8, 10, 12, 20, 100];

/* ----- What each row shows ----- */

/** Those who are still there have the name that the DM gave them since. */
const nameOf = (session, it) => session.fighter(it.id)?.name ?? it.name;

function lookAt (session, {id, by, turn, roll, results = [], text, isNote}) {
	const doer = by && session.fighter(by.id);
	return {
		id,
		by: by && by.id !== turn?.id ? {name: nameOf(session, by), side: doer?.side} : null,
		canOpen: !!doer,
		roll,
		results: results.map(it => ({...it, name: nameOf(session, it)})),
		text,
		isNote,
	};
}

/** The rows: a heading for each turn, and what was done in it. */
function rowsOf (session) {
	const rows = [];
	let last = null;
	for (const it of session.encounter.log) {
		const turn = `${it.round}/${it.turn?.id}`;
		if (turn !== last) rows.push({isTurn: true, round: it.round, name: it.turn ? nameOf(session, it.turn) : rows.length ? "After the fight" : "Before the fight"});
		last = turn;
		rows.push(lookAt(session, it));
	}
	return rows;
}

/* ----- Drawing them ----- */

const drawTurn = ({round, name}) => h("li", {class: "log-turn"}, h("strong", {}, name), round && h("span", {}, `Round ${round}`));

/** "18 to hit · 22 fire" */
function drawNumbers (roll) {
	const {isCritical, isFumble, total, dice} = roll.hit ? readHit(roll) : {};
	const parts = damageOf(roll, isCritical);
	const sum = parts.reduce((all, it) => all + it.amount, 0);
	return h("span", {class: "log-numbers"},
		!!roll.hit && h("b", {class: isCritical ? "is-best" : isFumble ? "is-worst" : "", title: dice.map(it => it.value).join(", ")}, total, roll.kind !== "check" && h("small", {}, isCritical ? " critical" : " to hit")),
		!!roll.save && h("span", {}, `DC ${roll.save.dc} ${ABILITY_NAMES[roll.save.ability].slice(0, 3)}`),
		!!parts.length && h("b", {class: `is-${roll.kind}`, title: parts.map(it => [it.rolls.map(({value}) => value).join(" + "), it.type].filter(Boolean).join(" ")).join(", ")}, sum, parts.map(({type}) => type && symbol("damage", type))),
	);
}

/** "Mira  hit  −22" */
const drawResult = ({kind}, {name, verdict, save, amount, isDown}) => h("li", {},
	h("span", {class: "log-target"}, name),
	!!verdict && (save != null || verdict !== "hit") && h("span", {class: "hint"}, VERDICTS[verdict][0].toLowerCase()),
	!!amount && h("b", {class: `is-${kind}`}, `${SIGNS[kind]}${amount}`),
	isDown && h("span", {class: "log-down"}, glyph("skull"), "down"),
);

function drawEntry (session, {id, by, canOpen, roll, results, text, isNote}) {
	const find = () => session.encounter.log.find(it => it.id === id);
	const who = by && h("span", {class: `log-by is-${by.side}`}, by.name);
	if (!roll) return h("li", {class: `log-entry ${isNote ? "is-note" : "is-event"}`}, h("p", {}, who, text));
	const open = () => {
		const {by: {id: from}, roll: {part}} = find();
		session.ui.marked = part;
		if (!wide.matches) openLog(false); // it covers what is shown
		session.open(from);
	};
	const line = [h("span", {class: "log-what"}, who, h("span", {}, roll.name)), drawNumbers(roll)];
	return h("li", {class: "log-entry"},
		h("div", {class: "log-line"},
			canOpen ? h("button", {type: "button", class: "log-main", title: "Show where it comes from", onclick: open}, line) : h("div", {class: "log-main"}, line),
			h("span", {class: "log-actions"},
				h("button", {type: "button", class: "icon-button", title: "Roll it again", ariaLabel: "Roll it again", onclick: () => session.amend(it => logRoll(it, session.table, rollAgain(find().roll)))}, glyph("rotate-right")),
				roll.kind !== "check" && h("button", {type: "button", class: "icon-button", title: "Choose who it is for", ariaLabel: "Choose who it is for", onclick: () => showOldRoll(session, find())}, glyph("bullseye")),
			),
		),
		!!results.length && h("ul", {}, results.map(it => drawResult(roll, it))),
	);
}

/* ----- Dice ----- */

function makeDice (session) {
	const roll = (part, opts) => session.amend(it => logRoll(it, session.table, rollFor(part, opts)));
	const input = h("input", {type: "text", placeholder: "2d6 + 3, or a note", ariaLabel: "Dice, or a note for the log", autocomplete: "off"});
	const enter = () => {
		const txt = input.value.trim();
		if (!txt) return;
		const typed = readDiceTyped(txt);
		input.value = "";
		if (typed) roll(...typed);
		else session.amend(it => logEvent(it, session.table, txt, {isNote: true}));
	};
	input.onkeydown = evt => { if (evt.key === "Enter") { evt.preventDefault(); enter(); } };
	return h("div", {class: "log-dice"},
		h("div", {class: "log-dies"}, DICE.map(faces => h("button", {type: "button", title: faces === 20 ? "Roll a d20. With Shift advantage, with Ctrl disadvantage" : `Roll a d${faces}`, onclick: evt => roll(...readDiceTyped(`1d${faces}${faces === 20 && evt.shiftKey ? " adv" : faces === 20 && (evt.ctrlKey || evt.metaKey) ? " dis" : ""}`))}, `d${faces}`))),
		h("div", {class: "log-input"}, input, h("button", {type: "button", class: "icon-button", title: "Roll it, or write it down", ariaLabel: "Roll it, or write it down", onclick: () => { enter(); input.focus(); }}, glyph("dice-d20"))),
	);
}

/** The log, with `draw` to bring it up to date. */
export function makeLog (session) {
	const list = h("ol", {"class": "log-list", "data-scroll": "log"});
	const drawRows = makeRows(list, it => it.isTurn ? drawTurn(it) : drawEntry(session, it));
	const empty = h("p", {class: "hint log-empty"}, "What you roll shows up here, turn by turn.");
	const close = () => { openLog(false); session.show(); };
	const clear = () => {
		session.change(it => { it.log = []; });
		session.offerUndo("The log is empty.");
	};
	const el = h("section", {class: "fight-log", ariaLabel: "Log"},
		h("header", {},
			h("h2", {}, "Log"),
			menuButton(icon("more"), () => [["Clear the log", clear]], {class: "icon-button", title: "More", ariaLabel: "More for the log"}),
			iconButton("close", "Close the log (L)", close),
		),
		empty,
		list,
		makeDice(session),
	);
	/** The last entry that was shown, to scroll to newer ones. */
	let last = null;
	const draw = () => {
		const {log} = session.encounter;
		empty.hidden = !!log.length;
		drawRows(rowsOf(session));
	};
	/** Once it is laid out. */
	const scroll = () => {
		const newest = session.encounter.log.at(-1);
		const key = newest && `${newest.id}/${newest.results?.length}`;
		if (key !== last) list.scrollTop = list.scrollHeight;
		last = key;
	};
	return {el, draw, scroll, focus: () => el.querySelector("input").focus()};
}
