import {colored, symbol} from "../tools/shared/symbols.js";
import {addResult, isInRound} from "./model/round.js";
import {HERO_DIE, spendHeroDie} from "./model/play.js";
import {glyph, signed} from "./view.js";
import {h, iconButton} from "../tools/shared/dom.js";
import {rollDice} from "./model/dice.js";
import {showNumber} from "./details.js";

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

/** `rolls` are {faces, value, isDropped, isHero}, and `actions` are [label, function]. */
function show ({label, total, rolls, plus, type = null, isBest = false, isWorst = false, actions = []}) {
	close();
	box = h("div", {class: `rolled ${isBest ? "is-best" : ""} ${isWorst ? "is-worst" : ""}`, popover: "manual", role: "status", onpointerenter: () => clearTimeout(timer), onpointerleave: hideLater},
		h("b", {class: "rolled-total"}, total),
		h("div", {class: "rolled-main"},
			h("strong", {}, label, type && [" ", symbol("damage", type)]),
			h("span", {class: "rolled-dice"}, rolls.map(it => h("span", {class: `die ${it.isDropped ? "is-dropped" : ""} ${it.isHero ? "is-hero" : ""}`, title: `d${it.faces}`}, Math.abs(it.value))), !!plus && h("span", {}, signed(plus))),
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

/**
 * Roll a check, save or attack, with `plusDice` such as " + 1d4", and with advantage or disadvantage as the `mode`.
 * `next(isCritical)` rolls what follows, such as the damage: {label, fn}. `onTotal(total, value)` gets the result and the number on the die, again after each change of it.
 * With a `session`, a hero die can be added after seeing the result. A die below `least` counts as that, and it is critical from `bestFrom` on.
 */
export function rollCheck (label, bonus, {next = null, plusDice = "", mode: usualMode = null, session = null, least = 0, bestFrom = 20, onTotal = () => {}} = {}) {
	const more = rollDice(plusDice);
	let hero = null;
	const draw = (dice, mode) => {
		const kept = dice.reduce((best, it) => (mode === "Disadvantage" ? it.value < best.value : it.value > best.value) ? it : best);
		const isBest = kept.value >= bestFrom;
		const total = Math.max(kept.value, least) + bonus + more.total + (hero?.total ?? 0);
		show({
			label: [label, mode?.toLowerCase(), kept.value < least && `counts as ${least}`].filter(Boolean).join(", "),
			total,
			rolls: [...dice.map(it => ({...it, isDropped: it !== kept})), ...more.rolls, ...(hero?.rolls ?? []).map(it => ({...it, isHero: true}))],
			plus: bonus,
			isBest,
			isWorst: kept.value === 1,
			actions: [
				...(mode ? [[`Without ${mode.toLowerCase()}`, () => draw(dice.slice(0, 1), null)]] : ["Advantage", "Disadvantage"].map(it => [it, () => draw([dice[0], d20()], it)])),
				session?.character.state.heroDice > 0 && !hero && ["Hero die", () => {
					hero = rollDice(HERO_DIE);
					session.change(spendHeroDie);
					draw(dice, mode);
				}],
				next && [isBest ? `Critical ${next.label}` : next.label, () => next.fn(isBest)],
			],
		});
		onTotal(total, kept.value);
	};
	draw(usualMode ? [d20(), d20()] : [d20()], usualMode);
}

/** Keep a result in the log of the combat, if this was used in it. */
function record (session, name, result) {
	if (isInRound(session.character, name)) session.amend(it => addResult(it, name, result));
}

/** Roll a number of the sheet (a Total), with the dice and the advantage that come with it. */
export const rollTotal = (session, label, total, opts = {}) => rollCheck(label, total.value, {session, plusDice: total.plusDice, mode: total.mode, least: total.least, onTotal: hit => record(session, label, {hit}), ...opts});

/** Roll damage, healing or any other dice. `actions` are what can follow, as [label, fn(total)], and `more` are dice that a critical hit doesn't double. */
export function rollAmount (session, label, dice, {type = null, isCritical = false, more = null, actions = []} = {}) {
	const {total: sum, rolls, plus} = rollDice(dice, {isCritical});
	const added = rollDice(more ?? "");
	const total = Math.max(0, sum + added.total);
	show({
		label: isCritical ? `${label}, critical` : label,
		total,
		rolls: [...rolls, ...added.rolls],
		plus,
		type,
		actions: [...actions.map(([txt, fn]) => [txt, () => { close(); fn(total); }]), ["Again", () => rollAmount(session, label, dice, {type, isCritical, more, actions})]],
	});
	if (session) record(session, label, {damage: total, type});
	return total;
}

/** A number that rolls when it is tapped, or shows where it comes from if the player doesn't roll in the app. `roll` does more than rolling. */
export function checkButton (session, label, get, {key, roll = null, ...opts} = {}) {
	const {isRollOff} = session.character.view;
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
		"onclick": () => { if (!session.character.view.isRollOff) roll(); },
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
		if (/d\d/.test(dice)) rollAmount(null, dice, dice, {type: el.nextElementSibling?.dataset.type ?? null});
	}, true); // before the site, which would open its own dice box
}
