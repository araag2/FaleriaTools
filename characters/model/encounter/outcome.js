import {keptOf, rollD20, rollDice, rollTwice, shortDice} from "../dice.js";
import {DAMAGE_TYPES} from "../equipment.js";
import {find, newDeath} from "./encounter.js";
import {hurtDying} from "./death.js";
import {reachPhases} from "./phases.js";
import {saveOf} from "../creatures.js";
import {shakeConcentration} from "./effects.js";

/**
 * All damage and healing goes the same way: a roll, those it is for, and what it does to each.
 *
 * A roll is {id, name, by, part, hit, damage, save, kind}. `by` is the id of who does it and `part` of what it does, or null.
 *   `hit`     {bonus, dice, mode}, or null if it isn't an attack. Two dice are always rolled, so that advantage can still be chosen afterwards.
 *   `damage`  [{type, dice, rolls, extra, plus}], where `extra` are the dice that a critical hit adds. Rolls that are `isDropped` don't count
 *   `save`    {ability, dc, isHalf}, or null
 *   `kind`    "damage", "heal", "temp", or "check" for a d20 that isn't for anyone, such as a saving throw
 *   `isCritical` is only there if the DM decided that
 *   `mode` is only there for dice that the DM rolled with advantage or disadvantage, without anything to hit
 * A target is {id, die, verdict, share}. `die` is its d20 for a save. The last two are only there if the DM decided them:
 *   `verdict` is "hit", "critical", "miss", "saved" or "failed", and `share` how much of the damage it takes: 0, 0.5, 1 or 2.
 */

const rollPart = ({dice, type}, mode, random) => {
	const {rolls, plus} = mode ? rollTwice(dice, mode, {random}) : rollDice(dice, {random});
	return {type, dice, rolls, extra: rollDice(dice, {random}).rolls, plus};
};

/**
 * Roll something that a creature can do (one of its `parts`), or dice that the DM typed. `mode` is "Advantage", "Disadvantage" or null.
 * That is about the d20 to hit, and about damage only for dice that are `isFree`: they are for anything.
 */
export const rollFor = ({id: part = null, name, hit = null, damage = [], save = null, kind = "damage", isFree = false}, {by = null, mode = null, random = Math.random} = {}) => ({
	id: crypto.randomUUID(),
	name,
	by,
	part,
	hit: hit == null ? null : {bonus: hit, dice: [rollD20(random), rollD20(random)], mode},
	damage: damage.map(it => rollPart(it, isFree ? mode : null, random)),
	save,
	kind,
	...isFree && {isFree, mode},
});

/** The same dice once more, with advantage or disadvantage as before unless there is another `mode`. */
export const rollAgain = ({part, name, hit, damage, save, kind, isFree, by, mode: own}, {mode = null, random = Math.random} = {}) => rollFor({id: part, name, hit: hit?.bonus, damage, save, kind, isFree}, {by, mode: mode ?? hit?.mode ?? own, random});

/** What the DM types: "14", "3d6 + 2", or with a type, "14 fire" or only "14 fi". Gives {dice, type}, or null if it can't be read. */
export function readTyped (txt) {
	const [, amount, typed] = /^\s*([\dd][\s\dd+\-−]*?)\s*([a-z]{2,})?\s*$/i.exec(txt) ?? [];
	const dice = shortDice(amount ?? "");
	const types = typed ? Object.values(DAMAGE_TYPES).filter(it => it.startsWith(typed.toLowerCase())) : [null];
	return dice !== "0" && types.length === 1 ? {dice, type: types[0]} : null;
}

const HOW = {adv: "Advantage", dis: "Disadvantage"};
/** Dice that the DM rolls for anything: "2d6 + 3 fire", or "d20 + 5 adv". Gives [part, {mode}] for rollFor, or null if there are no dice in it. */
export function readDiceTyped (txt) {
	const [, typed, how] = /^(.*?)(?:\s*\b(adv|dis)[a-z]*)?\s*$/i.exec(txt) ?? [];
	const part = readTyped(typed ?? "");
	if (!part || !/d\d/.test(part.dice)) return null;
	const mode = HOW[how?.toLowerCase()] ?? null;
	const [isPlain, plus = "0"] = part.type ? [] : /^1d20(?: ([+-] \d+))?$/.exec(part.dice) ?? [];
	return [isPlain ? {name: part.dice.slice(1), hit: Number(plus.replace(" ", "")), kind: "check"} : {name: part.dice, damage: [part], isFree: true}, {mode}];
}

export const newTarget = (id, random = Math.random) => ({id, die: rollD20(random).value});

/** What the d20 says: {dice, kept, total, isCritical, isFumble}. The dice are those that were rolled for it. */
export function readHit ({hit: {bonus, dice, mode}, isCritical = null}) {
	const used = mode ? dice : dice.slice(0, 1);
	const kept = keptOf(used, mode);
	return {dice: used, kept, total: kept.value + bonus, isCritical: isCritical ?? kept.value === 20, isFumble: kept.value === 1};
}

const sum = list => list.reduce((all, it) => all + (it.isDropped ? 0 : it.value), 0);
/** The damage by type: [{type, amount, rolls}] */
export const damageOf = ({damage}, isCritical = false) => damage.map(({type, rolls, extra, plus}) => {
	const all = isCritical ? [...rolls, ...extra] : rolls;
	return {type, rolls: all, plus, amount: Math.max(0, sum(all) + plus)};
});

/** What its defenses do with a type of damage: {factor, notes}. The notes are about those that only count sometimes. */
export function defenseFor ({defenses}, type) {
	const of = kind => defenses[kind].filter(it => it.types.includes(type));
	const isSure = kind => of(kind).some(it => !it.note);
	return {
		factor: isSure("immune") ? 0 : (isSure("resist") ? 0.5 : 1) * (isSure("vulnerable") ? 2 : 1),
		notes: Object.entries({immune: "Immune", resist: "Resistant", vulnerable: "Vulnerable"}).flatMap(([kind, label]) => of(kind).filter(it => it.note).map(it => `${label} to ${type} ${it.note}`)),
	};
}

const verdictOf = (roll, fighter, {die, verdict}) => {
	if (verdict) return verdict;
	if (roll.hit) {
		const {total, isCritical, isFumble} = readHit(roll);
		return isCritical ? "critical" : !isFumble && total >= fighter.ac ? "hit" : "miss";
	}
	if (!roll.save) return "hit";
	if (fighter.hero) return null; // the player rolls
	return die + saveOf(fighter, roll.save.ability) >= roll.save.dc ? "saved" : "failed";
};

/**
 * What a roll does to a target: {verdict, amount, factors, notes, save}. `amount` is null as long as it isn't known whether the save was made.
 * `save` is the total of the target's own roll. Halves are rounded down, first for the save and then for what it resists. A minion takes nothing if it saves.
 */
export function outcomeOf (roll, fighter, target) {
	const verdict = verdictOf(roll, fighter, target);
	const parts = damageOf(roll, verdict === "critical");
	const save = roll.save && !fighter.hero ? target.die + saveOf(fighter, roll.save.ability) : null;
	const defenses = roll.kind === "damage" ? parts.map(it => defenseFor(fighter, it.type)) : parts.map(() => ({factor: 1, notes: []}));
	const out = {verdict, save, notes: [...new Set(defenses.flatMap(it => it.notes))], factors: defenses.map(it => it.factor)};
	if (target.share != null) return {...out, amount: Math.floor(parts.reduce((all, it) => all + it.amount, 0) * target.share)};
	if (!verdict) return {...out, amount: null};
	const part = {miss: 0, saved: roll.save?.isHalf && !fighter.isMinion ? 0.5 : 0}[verdict] ?? 1;
	return {...out, amount: parts.reduce((all, it, i) => all + Math.floor(Math.floor(it.amount * part) * defenses[i].factor), 0)};
}

/* ----- What happens to them ----- */

/** Temporary hit points go first. `hp` is the maximum. */
export function hurt (it, hp, amount) {
	const absorbed = Math.min(it.temp, amount);
	it.temp -= absorbed;
	it.damage = Math.min(hp, it.damage + amount - absorbed);
}
export function heal (it, hp, amount) {
	it.damage = Math.max(0, Math.min(hp, it.damage) - amount);
	it.death = newDeath();
}
/** They don't add up: the higher ones count. */
export function gainTemporary (it, amount) { it.temp = Math.max(it.temp, amount); }

const DO = {damage: hurt, heal, temp: (it, _, amount) => gainTemporary(it, amount)};

/** Do a roll to all its targets. Gives what it did, for the log. `phases` are those that began with it, as [{name, note, hp}]. */
export const applyRoll = (encounter, table, roll, targets) => targets.map(target => {
	const fighter = [...table.fighters, ...table.reserve].find(it => it.id === target.id);
	const stored = find(encounter, target.id);
	const {verdict, save, amount} = outcomeOf(roll, fighter, target);
	stored.damage ??= fighter.damage;
	if (amount) DO[roll.kind](stored, fighter.hp, amount);
	const isHurt = !!amount && roll.kind === "damage";
	const isDead = isHurt && !!fighter.hero && hurtDying(encounter, fighter, {amount, isCritical: verdict === "critical"});
	const phases = isHurt ? reachPhases(encounter, fighter) : [];
	const isDown = stored.damage >= fighter.hp && !phases.some(it => it.hp);
	if (isHurt) shakeConcentration(encounter, table, fighter.id, {amount, isDown});
	return {id: fighter.id, name: fighter.name, verdict, save, amount, isDown: isDown && !fighter.isDown, ...isDead && {isDead}, ...phases.length && {phases: phases.map(({name, note, hp: now}) => ({name, note, hp: now}))}};
});
