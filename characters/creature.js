import {DAMAGE_TYPES} from "./model/equipment.js";
import {colored, symbol} from "../tools/shared/symbols.js";
import {ABILITY_NAMES, sentence} from "./model/rules.js";
import {h, icon} from "../tools/shared/dom.js";
import {portrait, signed} from "./view.js";
import {abilityRows} from "./model/creatures.js";
import {toText} from "./texts.js";

/**
 * A creature to play with (see model/creatures.js): its numbers and what it can do, to roll by tapping them. The Summons tab and encounters both draw theirs with this.
 * `play` says what a tap does: {check(name, bonus), use(part), damage(part, at)}. Without it, there are only the numbers.
 */

export const TYPES = ["aberration", "beast", "celestial", "construct", "dragon", "elemental", "fey", "fiend", "giant", "humanoid", "monstrosity", "ooze", "plant", "undead"];

/** The types of damage to pick from: [["fire", "Fire"]] */
export const DAMAGES = [[null, "No type"], ...Object.values(DAMAGE_TYPES).sort().map(it => [it, sentence(it)])];

/** Its picture, or the sign of its type. Without the picture, for example offline, its letters are there. */
export function drawToken ({name, picture, type}, fallback = null) {
	const el = h("span", {class: "summon-token"}, picture ? portrait(picture, name) : symbol("creature", type ?? "") ?? fallback);
	el.querySelector("img")?.addEventListener("error", () => el.replaceChildren(portrait(null, name)));
	return el;
}

const rollButton = (key, value, roll) => roll
	? h("button", {"type": "button", "class": "roll-button", "title": `Roll ${key}`, "data-key": `roll/${key}`, "onclick": roll}, signed(value))
	: h("b", {class: "roll-button"}, signed(value));

/** The six abilities with their saves. `bonus` is what is added to all saves. */
export function drawAbilities (creature, play, {bonus = 0} = {}) {
	const roll = (label, value) => rollButton(`${creature.name}: ${label}`, value, play && (() => play.check(label, value)));
	return h("div", {class: "summon-abilities"}, abilityRows(creature).map(({save: own, ...it}) => ({...it, save: own + bonus})).map(({id, name, check, save}) => colored(h("div", {class: "ability"},
		h("span", {class: "ability-name", title: name}, id.toUpperCase()),
		roll(name, check),
		h("div", {class: `ability-save ${save === check ? "" : "is-proficient"}`}, h("span", {}, "Save"), roll(`${name} save`, save)),
	), "ability", name)));
}

/** Its skills, or null without any. */
export const drawSkills = ({name, skills}, play) => Object.keys(skills).length ? h("div", {class: "summon-skills"}, Object.entries(skills).map(([skill, value]) => h("span", {}, sentence(skill), rollButton(`${name}: ${sentence(skill)}`, value, play && (() => play.check(sentence(skill), value)))))) : null;

export const drawSave = ({ability, dc}) => colored(h("span", {class: "save-chip", title: `The target makes a ${ABILITY_NAMES[ability]} save against ${dc}`}, ability.toUpperCase(), h("b", {}, dc)), "ability", ABILITY_NAMES[ability]);

/** The numbers of something that it can do: the save, the bonus to hit, and the damage. */
export const drawNumbers = (creature, part, play = null) => [
	!!part.save && drawSave(part.save),
	part.hit != null && rollButton(`${creature.name}: ${part.name}`, part.hit, play && (() => play.use(part))),
	!!part.damage && drawDamage(part, play),
];
const drawDamage = (part, play) => part.damage.map(({dice, type}, at) => {
	const sign = type && symbol("damage", type);
	const el = play ? h("button", {"type": "button", "class": "roll-button is-dice", "title": `Roll the damage of ${part.name}`, "data-key": `dice/${part.id}/${at}`, "onclick": () => play.damage(part, at)}, dice, sign) : h("b", {class: "roll-button is-dice"}, dice, sign);
	return type ? colored(el, "damage", type) : el;
});

/** One of the things that it can do. `open` is a Set with the ids of those whose text is shown. */
export function drawPart (creature, part, play, open) {
	const el = h("div", {class: "feature"});
	const text = () => h("div", {class: "feature-text"}, toText(part.entries));
	const button = h("button", {"type": "button",
		"class": "line-main",
		"ariaExpanded": `${open.has(part.id)}`,
		"data-key": `part/${part.id}`,
		"disabled": !part.entries.length,
		"onclick": () => {
			const shown = el.querySelector(".feature-text");
			if (shown) shown.remove();
			else el.append(text());
			open[shown ? "delete" : "add"](part.id);
			button.ariaExpanded = `${!shown}`;
		}}, !!part.entries.length && icon("open"), h("span", {class: "line-name"}, part.name));
	el.append(h("div", {class: "line"},
		button,
		drawNumbers(creature, part, play),
	));
	if (open.has(part.id)) el.append(text());
	return el;
}
