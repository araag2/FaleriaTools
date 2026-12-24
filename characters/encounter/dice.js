import {glyph, segments, signed} from "../view.js";
import {h} from "../../tools/shared/dom.js";
import {readHit} from "../model/encounter/outcome.js";

/** What each die says, and with what the next roll is made. */

const SIGNS = {Disadvantage: "angles-down", Advantage: "angles-up"};
const drawMode = mode => h("span", {title: mode}, glyph(SIGNS[mode]), h("span", {class: "mode-name"}, mode));

/** Advantage or disadvantage for the next roll, wherever that is made. `key` tells several of these on the page apart. */
export const modeSwitch = (session, key) => h("div", {class: "mode-switch"}, segments(
	[["Disadvantage", drawMode("Disadvantage")], [null, "Normal"], ["Advantage", drawMode("Advantage")]],
	session.ui.mode,
	to => { session.ui.mode = to; session.show(); },
	{key: `${key}/mode`},
));

/** With Shift, a roll has advantage, and with Ctrl disadvantage, whatever is set. */
export const modeOf = ({ui}, evt) => evt.shiftKey ? "Advantage" : evt.ctrlKey || evt.metaKey ? "Disadvantage" : ui.mode;

/** The mark of a roll that was made with one, or null. */
export function modeMark ({hit, mode = null}) {
	const now = hit?.mode ?? mode;
	return now && h("span", {class: `mode-mark is-${now.toLowerCase()}`, title: `With ${now.toLowerCase()}`}, glyph(SIGNS[now]));
}

const LUCK = {1: "is-worst", 20: "is-best"};
const drawDie = ({faces, value, isDropped = false}) => h("span", {class: `die ${isDropped ? "is-dropped" : faces === 20 ? LUCK[value] ?? "" : ""}`, title: `d${faces}${isDropped ? ", doesn't count" : ""}`}, `${value < 0 ? "−" : ""}${Math.abs(value)}`);

/** All dice of a sum, and what is added to them. */
export const drawDice = ({rolls, plus}) => [rolls.map(drawDie), !!plus && h("span", {class: "die-plus"}, signed(plus))];

/** The d20s of an attack or a check, as drawDice takes them. */
export function hitDice (roll) {
	const {dice, kept} = readHit(roll);
	return {rolls: dice.map(it => ({...it, isDropped: it !== kept})), plus: roll.hit.bonus};
}
