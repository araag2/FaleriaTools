import {colored, symbol} from "../tools/shared/symbols.js";
import {h, iconButton} from "../tools/shared/dom.js";
import {rollDice} from "./model/dice.js";
import {showNumber} from "./details.js";
import {signed} from "./view.js";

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

/** `rolls` are {faces, value, isDropped}, and `actions` are [label, function]. */
function show ({label, total, rolls, plus, type = null, isBest = false, isWorst = false, actions = []}) {
	close();
	box = h("div", {class: `rolled ${isBest ? "is-best" : ""} ${isWorst ? "is-worst" : ""}`, popover: "manual", role: "status", onpointerenter: () => clearTimeout(timer), onpointerleave: hideLater},
		h("b", {class: "rolled-total"}, total),
		h("div", {class: "rolled-main"},
			h("strong", {}, label, type && [" ", symbol("damage", type)]),
			h("span", {class: "rolled-dice"}, rolls.map(it => h("span", {class: `die ${it.isDropped ? "is-dropped" : ""}`, title: `d${it.faces}`}, Math.abs(it.value))), !!plus && h("span", {}, signed(plus))),
		),
		h("div", {class: "rolled-actions"}, actions.filter(Boolean).map(([txt, onclick]) => h("button", {type: "button", class: "text-button", onclick}, txt))),
		iconButton("close", "Close", close),
	);
	if (type) colored(box, "damage", type);
	(document.querySelector("dialog[open]") ?? document.body).append(box);
	box.showPopover();
	hideLater();
}

const d20 = () => rollDice("1d20").rolls[0];

/** Roll a check, save or attack. `next(isCritical)` rolls what follows, such as the damage: {label, fn}. `onRoll(value)` gets the number on the die. */
export function rollCheck (label, bonus, {next = null, onRoll = () => {}} = {}) {
	const draw = (dice, mode) => {
		const kept = dice.reduce((best, it) => (mode === "Disadvantage" ? it.value < best.value : it.value > best.value) ? it : best);
		const isBest = kept.value === 20;
		show({
			label: mode ? `${label}, ${mode.toLowerCase()}` : label,
			total: kept.value + bonus,
			rolls: dice.map(it => ({...it, isDropped: it !== kept})),
			plus: bonus,
			isBest,
			isWorst: kept.value === 1,
			actions: [
				...(mode ? [] : ["Advantage", "Disadvantage"].map(it => [it, () => draw([...dice, d20()], it)])),
				next && [isBest ? `Critical ${next.label}` : next.label, () => next.fn(isBest)],
			],
		});
		return kept.value;
	};
	onRoll(draw([d20()], null));
}

/** Roll damage, healing or any other dice. */
export function rollAmount (label, dice, {type = null, isCritical = false} = {}) {
	const {total, rolls, plus} = rollDice(dice, {isCritical});
	show({label: isCritical ? `${label}, critical` : label, total: Math.max(0, total), rolls, plus, type, actions: [["Again", () => rollAmount(label, dice, {type, isCritical})]]});
	return total;
}

/** A number that rolls when it is tapped, or shows where it comes from if the player doesn't roll in the app. */
export const checkButton = (session, label, get, {key, ...opts} = {}) => h("button", {
	"type": "button",
	"class": "roll-button",
	"title": session.character.view.isRollOff ? "Where it comes from" : `Roll ${label}`,
	"data-key": `roll/${label}`,
	"onclick": () => session.character.view.isRollOff ? showNumber(session, label, get, {key}) : rollCheck(label, get(session.sheet).value, opts),
}, signed(get(session.sheet).value));

/** Dice that roll when they are tapped: "1d8 + 3" with the icon and color of the damage. */
export function diceButton (session, label, dice, {type = null, isHealing = false} = {}) {
	const sign = type ? symbol("damage", type) : null;
	const el = h("button", {
		"type": "button",
		"class": `roll-button is-dice ${isHealing ? "is-healing" : ""}`,
		"title": type ? `${label}: ${type} damage` : label,
		"data-key": `dice/${label}/${dice}`,
		"onclick": () => { if (!session.character.view.isRollOff) rollAmount(label, dice, {type}); },
	}, dice, sign);
	return type ? colored(el, "damage", type) : el;
}

/** Roll the dice in texts when they are tapped. */
export function rollTextDice () {
	document.addEventListener("click", evt => {
		const el = evt.target.closest?.(".ve-roller[data-packed-dice]");
		if (!el) return;
		evt.stopPropagation();
		const {toRoll, displayText, subType} = JSON.parse(el.dataset.packedDice);
		const dice = subType === "d20" ? toRoll : displayText ?? toRoll;
		if (/d\d/.test(dice)) rollAmount(dice, dice, {type: el.nextElementSibling?.dataset.type ?? null});
	}, true); // before the site, which would open its own dice box
}
