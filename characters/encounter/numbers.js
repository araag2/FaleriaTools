import {colored, symbol} from "../../tools/shared/symbols.js";
import {glyph, shortSpeeds, signed} from "../view.js";
import {abilityRows} from "../model/creatures.js";
import {askAmount} from "./amount.js";
import {drawHitPointBar} from "../hit-points.js";
import {h} from "../../tools/shared/dom.js";
import {sentence} from "../model/rules.js";

/** The numbers of a fighter, in as little room as possible. `play.check(name, bonus)` rolls one. */

/** Where the hit points of a boss begin its next phases. */
export const marksOf = ({phases}) => phases.filter(it => !it.isBegun && it.at > 0).map(it => it.at);

export const drawVitals = (session, {id, ac, hp, left, temp, speed, isDown, isMinion, phases}, pane) => h("div", {class: "vitals"},
	h("button", {"type": "button", "class": "vital is-hp", "title": "Hit points: click for damage and healing", "data-key": `${pane}/hp`, "onclick": evt => askAmount(session, [id], evt.currentTarget)},
		h("span", {class: "vital-line"}, glyph("heart"), h("b", {}, left), h("span", {}, `/ ${hp}`), !!temp && h("em", {title: "Temporary hit points"}, `+${temp}`), isDown ? h("em", {class: "is-down"}, "Down") : isMinion && h("span", {title: "Any damage takes it down"}, "Minion")),
		drawHitPointBar(left, hp, marksOf({phases})),
	),
	h("div", {class: "vital", title: "Armor class"}, glyph("shield-halved"), h("b", {}, ac)),
	!!speed && h("div", {class: "vital is-speed", title: "Speed"}, glyph("person-running"), h("span", {}, shortSpeeds(speed))),
);

/** The six abilities: the score, what it adds to a check, and to a save. */
export const drawScores = (creature, {check}) => h("div", {class: "scores"}, abilityRows(creature).map(({id, name, score, check: bonus, save}) => {
	const button = (label, value, props, ...more) => h("button", {"type": "button", "title": `Roll a ${label}`, "data-key": `roll/${label}`, "onclick": () => check(label, value), ...props}, more, signed(value));
	return colored(h("div", {class: "score"},
		h("span", {class: "score-name", title: `${name} ${score}`}, id.toUpperCase(), h("small", {}, score)),
		button(`${name} check`, bonus, {class: "score-check"}),
		button(`${name} save`, save, {class: `score-save ${save === bonus ? "" : "is-proficient"}`}, glyph("shield-halved")),
	), "ability", name);
}));

const chip = (kind, name) => colored(h("span", {class: "grant"}, symbol(kind, name), sentence(name)), kind, name);
const DEFENSES = [["vulnerable", "Vulnerable", "damage"], ["resist", "Resists", "damage"], ["immune", "Immune", "damage"], ["conditionImmune", "Can't be", "condition"]];

/** What it resists and the like, or null if there is nothing. */
export function drawDefenses ({defenses}) {
	const rows = DEFENSES.filter(([id]) => defenses[id].length);
	return rows.length ? h("dl", {class: "defenses"}, rows.map(([id, label, kind]) => h("div", {},
		h("dt", {}, label),
		defenses[id].map(({types, note}) => h("dd", {}, types.map(it => chip(kind, it)), !!note && h("small", {}, note))),
	))) : null;
}

/** Its skills, to roll, or null without any. */
export function drawSkills ({skills}, {check}) {
	const all = Object.entries(skills);
	return all.length ? h("div", {class: "skill-chips"}, all.map(([skill, value]) => colored(h("button", {"type": "button", "class": "grant", "title": `Roll ${sentence(skill)}`, "data-key": `roll/${skill}`, "onclick": () => check(sentence(skill), value)}, symbol("skill", skill), sentence(skill), h("b", {}, signed(value))), "skill", skill))) : null;
}
