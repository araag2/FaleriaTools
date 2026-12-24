import {colored, symbol} from "../tools/shared/symbols.js";
import {ACTIVATIONS} from "./model/activation.js";
import {h} from "../tools/shared/dom.js";

/** What it takes to use something: an action, a bonus action, a reaction, concentration, a ritual. Each looks the same everywhere: a shape, a color and a word. */

const LABELS = {...Object.fromEntries(ACTIVATIONS), move: "Movement", summon: "Summoned", mythic: "Mythic action", lair: "Lair action", concentration: "Concentration", ritual: "Ritual"};

/** A mark with its word, or only the shape where there is little room. */
export function useMark (kind, {isShort = false, label = LABELS[kind]} = {}) {
	return colored(h("span", {class: `use-mark ${isShort ? "is-short" : ""}`, title: label, role: isShort ? "img" : null, ariaLabel: isShort ? label : null}, symbol("use", kind), !isShort && h("span", {}, label)), "use", kind);
}

/** Those of a spell: how it is cast, concentration and ritual. `short` is from shortSpell. `isWithTime` is for where the place doesn't already say how it is cast. */
export const spellMarks = ({unit, time, isConcentration, isRitual}, {isShort = false, isWithTime = true} = {}) => [
	isWithTime && (unit in LABELS ? useMark(unit, {isShort}) : useMark("time", {isShort, label: time})),
	isConcentration && useMark("concentration", {isShort}),
	isRitual && useMark("ritual", {isShort}),
];
