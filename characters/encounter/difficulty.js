import {DIFFICULTIES, difficultyOf} from "../model/encounter/difficulty.js";
import {bubble, h} from "../../tools/shared/dom.js";
import {glyph} from "../view.js";

/** How hard a fight is for the party that is in it: a word, and how it comes about after a click. */

const NAMES = Object.fromEntries(DIFFICULTIES);
const write = number => Math.floor(number).toLocaleString("en-US");
const many = (count, one, several) => `${count} ${count === 1 ? one : several}`;

/** Where a number is on a bar that has a part of the same size up to each step, and one for what is beyond the last. */
function placeOf (sum, steps) {
	const i = steps.findIndex(step => sum < step);
	const from = steps[i - 1] ?? 0;
	const within = i === -1 ? 1 - steps.at(-1) / sum : (sum - from) / (steps[i] - from);
	return ((i === -1 ? steps.length : i) + within) / (steps.length + 1);
}

function explain (session) {
	const {fighters, reserve} = session.table;
	const it = difficultyOf(fighters);
	if (!it) return [];
	const all = reserve.some(({side}) => side === "foe") && difficultyOf([...fighters, ...reserve]);
	const sum = it.xp * it.times;
	const bar = h("div", {class: "difficulty-bar"}, h("i", {title: "This fight"}), DIFFICULTIES.slice(1).map(([id, name]) => h("span", {}, h("b", {}, name), write(it.budget[id]))));
	bar.style.setProperty("--at", `${placeOf(sum, DIFFICULTIES.slice(1).map(([id]) => it.budget[id])) * 100}%`);
	const names = [...new Set(it.left.map(({base, isMinion}) => isMinion ? `${base} (minion)` : `${base} (no challenge rating)`))];
	return [
		h("strong", {}, `${NAMES[it.id]} for ${many(it.heroes, "character", "characters")}`),
		bar,
		h("p", {}, `${write(it.xp)} XP${it.times === 1 ? "" : ` × ${it.times} for ${many(it.monsters, "enemy", "enemies")} = ${write(sum)}`}. Each character gets ${write(it.xp / it.heroes)} XP.`),
		all && all.id !== it.id && h("p", {}, `With the reserve, it is ${NAMES[all.id].toLowerCase()}.`),
		names.length > 0 && h("p", {class: "hint"}, `Not counted: ${names.join(", ")}.`),
		h("p", {class: "hint"}, "By the rules of 2014, with the levels of your party."),
	];
}

/** The word for it, or null without a party or enemies. */
export function difficultyMark (fighters) {
	const it = difficultyOf(fighters);
	return it && h("span", {class: `difficulty is-${it.id}`}, glyph("gauge-high"), NAMES[it.id]);
}
/** With what is behind it after a click. */
export function difficultyButton (session) {
	const mark = difficultyMark(session.table.fighters);
	return mark && h("button", {"type": "button", "class": "difficulty-button", "title": "How hard it is for your party", "data-key": "difficulty", "onclick": evt => bubble(evt.currentTarget, () => explain(session), {class: "difficulty-box"})}, mark, h("span", {}, `${write(difficultyOf(session.table.fighters).xp)} XP`));
}
