import {SIGNS, VERDICTS, showOldRoll} from "./result.js";
import {damageOf, readDiceTyped, readHit, rollAgain, rollFor} from "../model/encounter/outcome.js";
import {drawDice, hitDice, modeMark, modeOf, modeSwitch} from "./dice.js";
import {fill, glyph, makeRows} from "../view.js";
import {h, icon, iconButton, menuButton} from "../../tools/shared/dom.js";
import {logEvent, logRoll} from "../model/encounter/log.js";
import {ABILITY_NAMES} from "../model/rules.js";
import {openLog, wide} from "./layout.js";
import {symbol} from "../../tools/shared/symbols.js";

/** The log at the side: what was done in each turn, newest last, by rounds that fold. Below it, dice for anything, which are rolled right into it. */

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

/** The log by rounds, and those by turns: [{id, round, turns: [{who, entries}]}] */
function roundsOf ({log}) {
	const rounds = [];
	for (const it of log) {
		if (it.round !== rounds.at(-1)?.round) rounds.push({id: it.id, round: it.round, turns: []});
		const {turns} = rounds.at(-1);
		if (it.isTurn || !turns.length || turns.at(-1).who?.id !== it.turn?.id) turns.push({who: it.turn, entries: []});
		if (!it.isTurn) turns.at(-1).entries.push(it);
	}
	return rounds;
}

/** Without a word from the DM, the last ones are open: this round, and what just happened before it. */
const OPEN_ROUNDS = 2;
const isRoundOpen = ({ui}, {id}, i, {length}) => ui.rounds.get(id) ?? i >= length - OPEN_ROUNDS;

/** What a folded round says: "12 rolls · Kobold 2 down" */
function sumUp (session, {turns}) {
	const entries = turns.flatMap(it => it.entries);
	const count = entries.filter(it => it.roll).length;
	const down = [...new Set(entries.flatMap(it => it.results ?? []).filter(it => it.isDown).map(it => nameOf(session, it)))];
	return [count && `${count} roll${count === 1 ? "" : "s"}`, down.length && `${down.join(", ")} down`].filter(Boolean).join(" · ");
}

/** The rows: a heading for each round and each turn, and what was done in it. */
function rowsOf (session) {
	const {current} = session.table;
	return roundsOf(session.encounter).flatMap((it, i, all) => {
		const isOpen = isRoundOpen(session, it, i, all);
		const label = it.round ? `Round ${it.round}` : i ? "After the fight" : "Before the fight";
		const head = {isRound: true, id: it.id, label, isOpen, note: isOpen ? "" : sumUp(session, it)};
		if (!isOpen) return [head];
		const rows = [head];
		for (const {who, entries} of it.turns) {
			const isNow = i === all.length - 1 && who?.id === current?.id && it.turns.at(-1).who === who;
			const named = who && {name: nameOf(session, who), side: session.fighter(who.id)?.side};
			// Turns in a row in which nothing happened share a line
			if (named && !entries.length && !isNow) {
				if (rows.at(-1).quiet) rows.at(-1).quiet.push(named);
				else rows.push({quiet: [named]});
				continue;
			}
			if (named) rows.push({isTurn: true, isNow, ...named});
			rows.push(...entries.map(entry => lookAt(session, entry)));
		}
		return rows;
	});
}
function foldAll (session, isOpen) {
	roundsOf(session.encounter).forEach(({id}, i, {length}) => session.ui.rounds.set(id, isOpen || i === length - 1));
	session.show();
}

/* ----- Drawing them ----- */

function drawRound (session, {id, label, isOpen, note}) {
	const toggle = () => {
		session.ui.rounds.set(id, !isOpen);
		session.show();
	};
	return h("li", {class: "log-round"}, h("button", {"type": "button", "ariaExpanded": `${isOpen}`, "data-key": `round/${id}`, "title": isOpen ? "Fold it" : "Show what happened", "onclick": toggle}, icon("open"), h("strong", {}, label), !!note && h("small", {}, note)));
}
const drawTurn = ({name, side, isNow}) => h("li", {class: `log-turn is-${side}`}, isNow && glyph("play"), h("strong", {}, name));
const drawQuiet = all => h("li", {class: "log-quiet", title: "Nothing was rolled in their turns"}, all.map(({name, side}) => [h("span", {class: `log-by is-${side}`}, name), " "]));

/** "18 to hit · 22 fire" */
function drawNumbers (roll) {
	const {isCritical, isFumble, total} = roll.hit ? readHit(roll) : {};
	const parts = damageOf(roll, isCritical);
	const sum = parts.reduce((all, it) => all + it.amount, 0);
	return h("span", {class: "log-numbers"},
		!!roll.hit && h("b", {class: isCritical ? "is-best" : isFumble ? "is-worst" : ""}, total, roll.kind !== "check" && h("small", {}, isCritical ? " critical" : " to hit")),
		!!roll.save && h("span", {}, `DC ${roll.save.dc} ${ABILITY_NAMES[roll.save.ability].slice(0, 3)}`),
		!!parts.length && h("b", {class: `is-${roll.kind}`}, sum, parts.map(({type}) => type && symbol("damage", type))),
	);
}

/** Below that, what each die said: "[17] [4] +5   [6] [2] +3 = 11 fire". Null if that is no more than the number itself. */
function drawAllDice (roll) {
	const parts = damageOf(roll, !!roll.hit && readHit(roll).isCritical);
	const isPlain = ({rolls, plus}) => rolls.length < 2 && !plus;
	const hit = roll.hit && hitDice(roll);
	const all = [
		hit && !(isPlain(hit) && !parts.length) && h("span", {}, drawDice(hit)),
		...parts.filter(it => it.rolls.length && (parts.length > 1 || !isPlain(it) || hit)).map(it => h("span", {}, drawDice(it), parts.length > 1 && h("b", {}, `= ${it.amount}`), parts.length > 1 && !!it.type && symbol("damage", it.type))),
	].filter(Boolean);
	return all.length ? h("div", {class: "log-each"}, all) : null;
}

/** "Mira  hit  −22" */
const drawResult = ({kind}, {name, verdict, save, amount, isDown, isDead, phases = []}) => h("li", {},
	h("span", {class: "log-target"}, name),
	!!verdict && (save != null || verdict !== "hit") && h("span", {class: "hint"}, VERDICTS[verdict][0].toLowerCase()),
	!!amount && h("b", {class: `is-${kind}`}, `${SIGNS[kind]}${amount}`),
	isDead ? h("span", {class: "log-down"}, glyph("skull"), "dead") : isDown && h("span", {class: "log-down"}, glyph("skull"), "down"),
	phases.map(it => h("span", {class: "log-phase"}, glyph("flag"), it.name)),
);

function drawEntry (session, {id, by, canOpen, roll, results, text, isNote}) {
	const find = () => session.encounter.log.find(it => it.id === id);
	const who = by && h("span", {class: `log-by is-${by.side}`}, by.name);
	if (!roll) return h("li", {class: `log-entry ${isNote ? "is-note" : "is-event"}`}, h("p", {}, who, who && " ", text));
	const open = () => {
		const {by: {id: from}, roll: {part}} = find();
		session.ui.marked = part;
		if (!wide.matches) openLog(false); // it covers what is shown
		session.open(from);
	};
	const line = [h("span", {class: "log-what"}, who, h("span", {}, roll.name, modeMark(roll))), drawNumbers(roll), drawAllDice(roll)];
	const again = evt => {
		const mode = modeOf(session, evt);
		session.ui.mode = null;
		session.amend(it => logRoll(it, session.table, rollAgain(find().roll, {mode})));
	};
	return h("li", {class: "log-entry"},
		h("div", {class: "log-line"},
			canOpen ? h("button", {type: "button", class: "log-main", title: "Show where it comes from", onclick: open}, line) : h("div", {class: "log-main"}, line),
			h("span", {class: "log-actions"},
				h("button", {type: "button", class: "icon-button", title: "Roll it again. With Shift advantage, with Ctrl disadvantage", ariaLabel: "Roll it again", onclick: again}, glyph("rotate-right")),
				roll.kind !== "check" && h("button", {type: "button", class: "icon-button", title: "Choose who it is for", ariaLabel: "Choose who it is for", onclick: () => showOldRoll(session, find())}, glyph("bullseye")),
			),
		),
		!!results.length && h("ul", {}, results.map(it => drawResult(roll, it))),
	);
}

/* ----- Dice ----- */

function makeDice (session) {
	/** What was typed can say it by itself: "d20 adv" */
	const roll = ([part, typed], evt) => {
		const mode = typed.mode ?? modeOf(session, evt);
		session.ui.mode = null;
		session.amend(it => logRoll(it, session.table, rollFor(part, {mode})));
	};
	const input = h("input", {type: "text", placeholder: "2d6 + 3, or a note", ariaLabel: "Dice, or a note for the log", autocomplete: "off"});
	const enter = evt => {
		const txt = input.value.trim();
		if (!txt) return;
		const typed = readDiceTyped(txt);
		input.value = "";
		if (typed) roll(typed, evt);
		else session.amend(it => logEvent(it, session.table, txt, {isNote: true}));
	};
	input.onkeydown = evt => { if (evt.key === "Enter") { evt.preventDefault(); enter(evt); } };
	const how = h("div", {class: "log-mode"});
	const el = h("div", {class: "log-dice"},
		how,
		h("div", {class: "log-dies"}, DICE.map(faces => h("button", {type: "button", title: `Roll a d${faces}. With Shift advantage, with Ctrl disadvantage`, onclick: evt => roll(readDiceTyped(`d${faces}`), evt)}, `d${faces}`))),
		h("div", {class: "log-input"}, input, h("button", {type: "button", class: "icon-button", title: "Roll it, or write it down", ariaLabel: "Roll it, or write it down", onclick: evt => { enter(evt); input.focus(); }}, glyph("dice-d20"))),
	);
	return {el, draw: () => fill(how, modeSwitch(session, "log"))};
}

/** The log, with `draw` to bring it up to date. */
export function makeLog (session) {
	const list = h("ol", {"class": "log-list", "data-scroll": "log"});
	const drawRows = makeRows(list, it => it.isRound ? drawRound(session, it) : it.quiet ? drawQuiet(it.quiet) : it.isTurn ? drawTurn(it) : drawEntry(session, it));
	const dice = makeDice(session);
	const empty = h("p", {class: "hint log-empty"}, "What you roll shows up here, turn by turn.");
	const close = () => { openLog(false); session.show(); };
	const clear = () => {
		session.change(it => { it.log = []; });
		session.offerUndo("The log is empty.");
	};
	const el = h("section", {class: "fight-log", ariaLabel: "Log"},
		h("header", {},
			h("h2", {}, "Log"),
			menuButton(icon("more"), () => [["Fold past rounds", () => foldAll(session, false)], ["Unfold all rounds", () => foldAll(session, true)], null, ["Clear the log", clear]], {class: "icon-button", title: "More", ariaLabel: "More for the log"}),
			iconButton("close", "Close the log (L)", close),
		),
		empty,
		list,
		dice.el,
	);
	/** The last entry that was shown, to scroll to newer ones. */
	let last = null;
	const draw = () => {
		const {log} = session.encounter;
		empty.hidden = !!log.length;
		drawRows(rowsOf(session));
		dice.draw();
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
