import {ENOUGH} from "./death.js";
import {asInLair, lairTurn} from "./lair.js";
import {newCreature} from "../creatures.js";
import {phasesOf} from "./phases.js";

/**
 * Works out an encounter: {title, fighters, turns, reserve, current}. The fighters are in the order of their turns, and `reserve` are those that aren't in the fight yet.
 * `turns` are the fighters and the lairs that have a turn (see lair.js), and `current` is the one whose turn it is.
 * Each has all its numbers:
 *   {...creature, id, name, base, side, hero, hp, left, damage, temp, initiative, used, isDown, isMissing, isChanged, isReserve, isInLair, isMinion, isHidden, alias, place, phases, death, isStable, isDead}
 * with the creature as in creatures.js. `hp` is the maximum, and `left` what is left of it. `roll` is what it rolls initiative with.
 * `place` says when it was added: 0 is the first. `base` is the name of its kind, "Goblin", and `name` the one it has in the fight, "Goblin 2".
 */

/** A player's character as a creature: the DM only knows some of its numbers, or all with `isKnown`. */
const heroAsCreature = ({name, player, level, ac, hp, initiative, passive, note, damage, more}) => ({...newCreature({name}), speed: null, ...more, isKnown: !!more, ac, hp, player, level, passive, note, hurt: damage, initiative: {bonus: initiative, mode: null}, parts: []});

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

/** `getCreature(fighter)` gives the creature that it is, with what the DM changed, or null if there is none in the books. */
export function buildEncounter (encounter, {getCreature, party = null}) {
	const all = encounter.fighters.map((it, place) => {
		const usual = it.hero ? heroAsCreature(party?.members.find(({id}) => id === it.hero) ?? it.own) : getCreature(it) ?? missing(it.ref);
		const creature = it.isInLair ? asInLair(usual) : usual;
		const phases = phasesOf(it, creature);
		const hp = it.isMinion ? 1 : Math.max(1, phases.findLast(one => one.isBegun && one.hp)?.hp ?? creature.hp);
		const damage = it.damage ?? creature.hurt ?? 0;
		const left = Math.max(0, hp - damage);
		const {id, side, hero, ref, nth, temp, initiative, tie, used, isReserve, isInLair, isMinion, death, isHidden, alias} = it;
		const isDown = left === 0;
		const isDead = !!hero && isDown && death.failed >= ENOUGH;
		const base = it.name || creature.name || (hero ? "Character" : "Creature");
		return {...creature, parts: partsOf(creature), roll: creature.initiative, base, id, side, hero, ref, nth, hp, left, damage, temp, initiative, tie, used, isReserve, isInLair, isMinion, isHidden, alias, place, phases, death, isDown, isDead, isStable: !!hero && isDown && !isDead && death.passed >= ENOUGH, isChanged: !hero && Object.keys(it.changes).length > 0};
	});
	const count = new Map();
	for (const it of all) if (!it.hero) count.set(it.base, (count.get(it.base) ?? 0) + 1);
	for (const it of all) it.name = !it.hero && (count.get(it.base) > 1 || it.nth > 1) ? `${it.base} ${it.nth}` : it.base;

	const fighters = all.filter(it => !it.isReserve).sort(byTurn);
	const turns = [...fighters, ...fighters.map(lairTurn).filter(Boolean)].sort(byTurn);
	const reserve = all.filter(it => it.isReserve);
	const everyone = [...fighters, ...reserve];
	const {combat} = encounter;
	return {
		title: describe(everyone, combat),
		fighters,
		turns,
		reserve,
		everyone,
		current: combat ? turns.find(it => it.id === combat.turn) ?? null : null,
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
