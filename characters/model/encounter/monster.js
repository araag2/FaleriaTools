import {ABILITIES, SKILLS, modifier} from "../rules.js";
import {setDamage, setHit, setSave} from "../creature-text.js";

/**
 * What the DM changes about a monster. It is kept as the parts of its book entry that are different, `changes`, such as {str: 18, hp: {average: 40}},
 * so everything else still follows the book, and the stat block shows it as if it were printed that way.
 * Each function here gives such changes for `ent`, the entry as it is so far.
 */

export const withChanges = (ent, changes) => Object.keys(changes).length ? {...ent, ...changes} : ent;

/** One that isn't in the books, as an entry like theirs. */
export const newEntry = ({name = "", hp = 10, ac = 10, initiative = 0, type = "humanoid"} = {}) => ({
	name,
	source: "",
	size: ["M"],
	type,
	speed: {walk: 30},
	...Object.fromEntries(ABILITIES.map(([id]) => [id, 10])),
	...setHitPoints(hp),
	...setArmor(ac),
	...setInitiativeBonus(initiative),
});

export function setHitPoints (hp) { return {hp: {special: `${hp}`}}; }
export function setArmor (ac) { return {ac: [ac]}; }
export function setInitiativeBonus (bonus) { return {initiative: {initiative: bonus}}; }

const write = number => `${number < 0 ? "" : "+"}${number}`;
const scoreOf = (ent, ability) => typeof ent[ability] === "number" ? ent[ability] : 10;
/** {dex: "+5"} with another number for one, or without it for null. */
function withBonus (bonuses, key, value) {
	const {[key]: _, ...others} = bonuses ?? {};
	return value === null ? others : {...others, [key]: write(value)};
}
export const setSavingThrow = (ent, ability, value) => ({save: withBonus(ent.save, ability, value)});
export const setSkill = (ent, skill, value) => ({skill: withBonus(ent.skill, skill, value)});

/** An ability score. Its saving throw and skills go along with it. */
export function setAbility (ent, ability, score) {
	const by = modifier(score) - modifier(scoreOf(ent, ability));
	const shift = (bonuses, isAlong) => Object.fromEntries(Object.entries(bonuses ?? {}).map(([key, val]) => [key, isAlong(key) && !Number.isNaN(Number.parseInt(val)) ? write(Number.parseInt(val) + by) : val]));
	const isPassive = ability === "wis" && typeof ent.passive === "number";
	return {[ability]: score, ...ent.save && {save: shift(ent.save, it => it === ability)}, ...ent.skill && {skill: shift(ent.skill, it => SKILLS[it] === ability)}, ...isPassive && {passive: ent.passive + by}};
}

/* ----- Speed and defenses ----- */

export const WAYS = ["walk", "fly", "swim", "climb", "burrow"];
const speedsOf = ({speed}) => typeof speed === "number" ? {walk: speed} : speed ?? {};
export const speedOf = (ent, way) => speedsOf(ent)[way]?.number ?? (typeof speedsOf(ent)[way] === "number" ? speedsOf(ent)[way] : null);
export function setSpeed (ent, way, feet) {
	const {[way]: was, ...others} = speedsOf(ent);
	return {speed: feet ? {...others, [way]: typeof was === "object" ? {...was, number: feet} : feet} : others};
}

export const DEFENSES = [["resist", "Resistances"], ["immune", "Immunities"], ["vulnerable", "Vulnerabilities"], ["conditionImmune", "Condition immunities"]];
/** As text: "fire", or "bludgeoning, piercing, slashing from nonmagical attacks" */
export const defensesOf = (ent, prop) => (ent[prop] ?? []).map(it => typeof it === "string" ? it : it.special ?? [it.preNote, (it[prop] ?? []).join(", "), it.note].filter(Boolean).join(" "));
export const addDefense = (ent, prop, type) => ({[prop]: [...ent[prop] ?? [], type]});
export const removeDefense = (ent, prop, i) => ({[prop]: ent[prop].filter((_, at) => at !== i)});

/* ----- What it can do ----- */

/** `at` is [prop, index], as in creatures.js. Another one of its kind may not have that part any more. */
const changeWith = (ent, [prop, i], fn) => ent[prop]?.[i] ? {[prop]: ent[prop].with(i, {...ent[prop][i], ...fn(ent[prop][i])})} : {};
const changePart = (ent, at, more) => changeWith(ent, at, () => more);
const changeEntries = (ent, at, fn) => changeWith(ent, at, ({entries = []}) => ({entries: fn(entries)}));

const LIMIT = / ?\(((?:recharge|costs? \d|\d+\/)[^()]*)\)/i;
/** "Fire Breath (Recharge 5–6)" as ["Fire Breath", "Recharge 5–6"]: how often it can be used is a part of its name. */
export const splitName = name => [name.replace(LIMIT, ""), LIMIT.exec(name)?.[1] ?? ""];
export const LIMITS = ["Recharge 6", "Recharge 5–6", "Recharge 4–6", "1/Day", "2/Day", "3/Day", "Recharges after a Short or Long Rest"];
export const COSTS = ["Costs 2 Actions", "Costs 3 Actions"];
/** `limit` is one of those, or "". */
export const namePart = (ent, at, name, limit) => changePart(ent, at, {name: `${name}${limit && ` (${limit})`}`.replace(/\(Recharge (\d)(?:[–-]6)?\)/i, (_, from) => `{@recharge${from === "6" ? "" : ` ${from}`}}`)});
export const setPartHit = (ent, at, hit) => changeEntries(ent, at, it => setHit(it, hit));
export const setPartSave = (ent, at, save) => changeEntries(ent, at, it => setSave(it, save));
export const setPartDamage = (ent, at, place, damage) => changeEntries(ent, at, it => setDamage(it, place, damage));
export const setPartEntries = (ent, at, entries) => changePart(ent, at, {entries});
export const addPart = (ent, prop, name) => ({[prop]: [...ent[prop] ?? [], {name, entries: []}]});
export const removePart = (ent, [prop, i]) => ({[prop]: (ent[prop] ?? []).filter((_, at) => at !== i)});

/** The numbers of a spellcaster are in the text above its spells. */
export const setCasting = (ent, at, {dc, attack}) => changeWith(ent, at, ({headerEntries = []}) => {
	let txt = JSON.stringify(headerEntries);
	if (dc != null) txt = txt.replace(/\{@dc \d+/, `{@dc ${dc}`);
	if (attack != null) txt = txt.replace(/\{@hit \+?-?\d+/, `{@hit ${attack}`);
	return {headerEntries: JSON.parse(txt)};
});
