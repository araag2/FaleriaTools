import {colored, symbol} from "../tools/shared/symbols.js";
import {glyph, signed} from "./view.js";
import {h, iconButton} from "../tools/shared/dom.js";
import {keptOf, rollD20, rollDice} from "./model/dice.js";
import {keepRoll} from "./model/roll-log.js";
import {showDetails, showNumber} from "./details.js";

/** Rolling dice: the result stays at the bottom of the page for a while, with what can follow, such as advantage or the damage. */

const SHOWN_FOR = 12000;
let box = null;
let timer = null;

function close () {
	box?.hidePopover();
	box?.remove();
	box = null;
}
function hideLater () {
	clearTimeout(timer);
	timer = setTimeout(close, SHOWN_FOR);
}

/* ----- The last rolls ----- */

const KEY = "faleria-characters-rolls";
/** Of one character, until the tab of the browser is closed: {of, rolls}. */
let kept = {of: null, rolls: []};
try { kept = JSON.parse(sessionStorage.getItem(KEY)) ?? kept; } catch { /* it starts empty */ }

function keep (change) {
	kept = {...kept, ...change};
	try { sessionStorage.setItem(KEY, JSON.stringify(kept)); } catch { /* only until the page is loaded again */ }
}
/** From now on, keep those of this character, by its id. Those of another one go. */
export function keepRollsOf (id) { if (id !== kept.of) keep({of: id, rolls: []}); }

export const showRolls = () => showDetails({
	title: "Your last rolls",
	content: kept.rolls.length
		? h("ol", {class: "rolls"}, kept.rolls.map(it => h("li", {class: classOf(it)}, drawResult(it), h("time", {}, new Date(it.at).toLocaleTimeString([], {hour: "2-digit", minute: "2-digit"})))))
		: h("p", {class: "hint"}, "Nothing yet. What you roll shows up here, until you open another character or close the page."),
});

/* ----- The box ----- */

const classOf = ({isBest, isWorst}) => isBest ? "is-best" : isWorst ? "is-worst" : "";
/** The total, what it was for, and what each die said. */
const drawResult = ({label, total, rolls, plus, type}) => [
	h("b", {class: "rolled-total"}, total),
	h("div", {class: "rolled-main"},
		h("strong", {}, label, type && [" ", colored(symbol("damage", type), "damage", type)]),
		h("span", {class: "rolled-dice"}, rolls.map(it => h("span", {class: `die ${it.isDropped ? "is-dropped" : ""} ${it.isHero ? "is-hero" : ""}`, title: `d${it.faces}`}, Math.abs(it.value))), !!plus && h("span", {}, signed(plus))),
	),
];

/** `rolls` are {faces, value, isDropped, isHero}, and `actions` are [label, function]. With `isAgain`, it is the last roll in another way. */
function show ({label, total, rolls, plus, type = null, isBest = false, isWorst = false, actions = [], isAgain = false}) {
	const roll = {label, total, rolls, plus, type, isBest, isWorst, at: Date.now()};
	keep({rolls: keepRoll(kept.rolls, roll, {isAgain})});
	close();
	box = h("div", {class: `rolled ${classOf(roll)}`, popover: "manual", role: "status", onpointerenter: () => clearTimeout(timer), onpointerleave: hideLater},
		drawResult(roll),
		h("div", {class: "rolled-actions"}, actions.filter(Boolean).map(([txt, onclick]) => h("button", {type: "button", class: "text-button", onclick}, txt))),
		iconButton("close", "Close", close),
	);
	if (type) colored(box, "damage", type);
	(document.querySelector("dialog[open]") ?? document.body).append(box);
	box.showPopover();
	hideLater();
}

/**
 * Roll a check, save or attack, with `plusDice` such as " + 1d4", and with advantage or disadvantage as the `mode`.
 * `next(isCritical)` rolls what follows, such as the damage: {label, fn}. `onTotal(total, value)` gets the result and the number on the die, again after each change of it.
 * With a `session`, a hero die can be added after seeing the result. A die below `least` counts as that, and it is critical from `bestFrom` on.
 */
export function rollCheck (label, bonus, {next = null, plusDice = "", mode: usualMode = null, session = null, least = 0, bestFrom = 20, onTotal = () => {}} = {}) {
	const more = rollDice(plusDice);
	let hero = null;
	const draw = (dice, mode, isAgain = true) => {
		const kept = keptOf(dice, mode);
		const isBest = kept.value >= bestFrom;
		const total = Math.max(kept.value, least) + bonus + more.total + (hero?.total ?? 0);
		show({
			label: [label, mode?.toLowerCase(), kept.value < least && `counts as ${least}`].filter(Boolean).join(", "),
			total,
			rolls: [...dice.map(it => ({...it, isDropped: it !== kept})), ...more.rolls, ...(hero?.rolls ?? []).map(it => ({...it, isHero: true}))],
			plus: bonus,
			isAgain,
			isBest,
			isWorst: kept.value === 1,
			actions: [
				...(mode ? [[`Without ${mode.toLowerCase()}`, () => draw(dice.slice(0, 1), null)]] : ["Advantage", "Disadvantage"].map(it => [it, () => draw([dice[0], rollD20()], it)])),
				session?.heroDice > 0 && !hero && ["Hero die", () => {
					hero = session.rollHeroDie();
					draw(dice, mode);
				}],
				next && [isBest ? `Critical ${next.label}` : next.label, () => next.fn(isBest)],
			],
		});
		onTotal(total, kept.value);
	};
	draw(usualMode ? [rollD20(), rollD20()] : [rollD20()], usualMode, false);
}

/** Roll a number of the sheet (a Total), with the dice and the advantage that come with it. */
export const rollTotal = (session, label, total, opts = {}) => rollCheck(label, total.value, {session, plusDice: total.plusDice, mode: total.mode, least: total.least, onTotal: hit => session.record(label, {hit}), ...opts});

/** Roll damage, healing or any other dice. `actions` are what can follow, as [label, fn(total)], and `more` are dice that a critical hit doesn't double.
 * `otherTypes` are kinds of damage that it can be instead, for the same roll. */
export function rollAmount (session, label, dice, {type = null, otherTypes = [], isCritical = false, more = null, actions = []} = {}) {
	const {total: sum, rolls, plus} = rollDice(dice, {isCritical});
	const added = rollDice(more ?? "");
	const total = Math.max(0, sum + added.total);
	const types = [type, ...otherTypes];
	const draw = (shown, isAgain) => {
		show({
			label: isCritical ? `${label}, critical` : label,
			total,
			rolls: [...rolls, ...added.rolls],
			plus,
			type: shown,
			isAgain,
			actions: [
				...types.filter(it => it !== shown).map(it => [`As ${it}`, () => draw(it, true)]),
				...actions.map(([txt, fn]) => [txt, () => { close(); fn(total); }]),
				["Again", () => rollAmount(session, label, dice, {type: shown, otherTypes: types.filter(it => it !== shown), isCritical, more, actions})],
			],
		});
		session?.record(label, {damage: total, type: shown});
	};
	draw(type, false);
	return total;
}

/** A number that rolls when it is tapped, or shows where it comes from if the player doesn't roll in the app. `roll` does more than rolling. */
export function checkButton (session, label, get, {key, roll = null, ...opts} = {}) {
	const {isRollOff} = session;
	const total = get(session.sheet);
	return h("button", {
		"type": "button",
		"class": `roll-button ${total.mode ? `is-${total.mode.toLowerCase()}` : ""}`,
		"title": isRollOff ? "Where it comes from" : `Roll ${label}${total.mode ? ` with ${total.mode.toLowerCase()}` : ""}`,
		"data-key": `roll/${label}`,
		"onclick": () => isRollOff ? showNumber(session, label, get, {key}) : roll ? roll() : rollTotal(session, label, get(session.sheet), opts),
	}, total.mode && glyph(total.mode === "Advantage" ? "angles-up" : "angles-down"), signed(total.value), !!total.plusDice && h("small", {}, total.plusDice));
}

/** Dice that roll when they are tapped: "1d8 + 3" with the icon and color of the damage. `roll` does more than rolling. */
export function diceButton (session, label, dice, {type = null, isHealing = false, roll = () => rollAmount(session, label, dice, {type})} = {}) {
	const sign = type ? symbol("damage", type) : null;
	const el = h("button", {
		"type": "button",
		"class": `roll-button is-dice ${isHealing ? "is-healing" : ""}`,
		"title": type ? `${label}: ${type} damage` : label,
		"data-key": `dice/${label}/${dice}`,
		"onclick": () => { if (!session.isRollOff) roll(); },
	}, dice, sign);
	return type ? colored(el, "damage", type) : el;
}

/**
 * Roll the dice in texts when they are tapped. The page can do it in its own way: the element sends "textroll" first,
 * with {name, dice, type, isD20, isHealing}, and `preventDefault` leaves out the box here.
 */
export function rollTextDice () {
	document.addEventListener("click", evt => {
		const el = evt.target.closest?.(".ve-roller[data-packed-dice]");
		if (!el) return;
		evt.stopPropagation();
		const {name, toRoll, displayText, subType} = JSON.parse(el.dataset.packedDice);
		const isD20 = subType === "d20";
		const dice = isD20 ? toRoll : displayText ?? toRoll;
		if (!/d\d/.test(dice)) return;
		const type = el.nextElementSibling?.dataset.type ?? null;
		if (el.dispatchEvent(new CustomEvent("textroll", {bubbles: true, cancelable: true, detail: {name, dice, type, isD20, isHealing: el.matches(".is-healing")}}))) rollAmount(null, dice, dice, {type});
	}, true); // before the site, which would open its own dice box
}
