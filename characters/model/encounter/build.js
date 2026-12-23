import {newCreature} from "../creatures.js";

/**
 * Works out an encounter: {title, fighters, current}. The fighters are in the order of their turns, each with all its numbers:
 *   {...creature, id, name, side, hero, ac, hp, left, damage, temp, initiative, isDown, isMissing}
 * with the creature as in creatures.js. `hp` is the maximum, and `left` what is left of it. `roll` is what it rolls initiative with.
 */

/** A player's character as a creature: the DM only knows some of its numbers. */
const heroAsCreature = ({name, player, level, ac, hp, initiative, passive, note}) => ({...newCreature({name}), speed: null, ac, hp, player, level, passive, note, initiative: {bonus: initiative, mode: null}, parts: []});

/** So that uses and what is open stay with a part each time the creature is read: "action/Bite" */
function nameParts (parts) {
	const count = {};
	return parts.map(it => {
		const id = `${it.unit}/${it.name}`;
		count[id] = (count[id] ?? 0) + 1;
		return {...it, id: count[id] > 1 ? `${id}/${count[id]}` : id};
	});
}
const NAMES = new WeakMap();
const partsOf = ({parts}) => NAMES.get(parts) ?? NAMES.set(parts, nameParts(parts)).get(parts);

const missing = ref => ({...newCreature({name: ref.split("|")[0]}), isMissing: true});

/** Compares two by who goes first. Without an initiative, they come last, the party before the others. */
const byTurn = (a, b) => (b.initiative ?? -Infinity) - (a.initiative ?? -Infinity) || (a.initiative == null ? (b.side === "party") - (a.side === "party") : b.tie - a.tie) || 0;

/** `getCreature(ref)` gives a creature of the books, or null if there is none. */
export function buildEncounter (encounter, {getCreature, party = null}) {
	const all = encounter.fighters.map(it => {
		const creature = it.hero ? heroAsCreature(party?.members.find(({id}) => id === it.hero) ?? it.own) : it.own ?? getCreature(it.ref) ?? missing(it.ref);
		const hp = Math.max(1, it.changes.hp ?? creature.hp);
		const left = Math.max(0, hp - it.damage);
		const base = creature.name || (it.hero ? "Character" : "Creature");
		const {name: _, initiative: roll, ...numbers} = creature;
		return {...numbers, parts: partsOf(creature), roll, base, id: it.id, side: it.side, hero: it.hero, ref: it.ref, nth: it.nth, own: it.own, given: it.name, ac: it.changes.ac ?? creature.ac, hp, left, damage: it.damage, temp: it.temp, initiative: it.initiative, tie: it.tie, isDown: left === 0};
	});
	const count = new Map();
	for (const it of all) if (!it.hero) count.set(it.base, (count.get(it.base) ?? 0) + 1);
	for (const it of all) it.name = it.given ?? (!it.hero && (count.get(it.base) > 1 || it.nth > 1) ? `${it.base} ${it.nth}` : it.base);

	const fighters = all.map((it, i) => [it, i]).sort(([a, i], [b, j]) => byTurn(a, b) || i - j).map(([it]) => it);
	const {combat} = encounter;
	return {
		title: describe(fighters, combat),
		fighters,
		current: combat ? fighters.find(it => it.id === combat.turn) ?? null : null,
	};
}

/** "5 characters · 8 × Kobold, Young Red Dragon · Round 3" */
function describe (fighters, combat) {
	const heroes = fighters.filter(it => it.side === "party").length;
	const kinds = new Map();
	for (const it of fighters) if (it.side !== "party") kinds.set(it.base, (kinds.get(it.base) ?? 0) + 1);
	return [
		heroes && `${heroes} character${heroes === 1 ? "" : "s"}`,
		[...kinds].map(([name, count]) => count > 1 ? `${count} × ${name}` : name).join(", "),
		combat && `Round ${combat.round}`,
	].filter(Boolean).join(" · ") || "Nobody yet";
}

/** What decides between two with the same initiative, at first: the higher Dexterity. */
export const tieOf = ({abilities}) => abilities.dex;
