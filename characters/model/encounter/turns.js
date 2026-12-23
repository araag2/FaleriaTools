import {keptOf, rollD20} from "../dice.js";
import {find} from "./encounter.js";
import {logEvent} from "./log.js";
import {renew} from "./uses.js";
import {tieOf} from "./build.js";

/** Initiative and turns. Each function changes an encounter; `table` is what build.js made of it before. */

/* ----- Initiative ----- */

const roll = ({bonus, mode}, random) => bonus + keptOf(mode ? [rollD20(random), rollD20(random)] : [rollD20(random)], mode).value;

/**
 * Roll for everyone except the players' characters: gives {id: number}. Those of a kind share a roll, unless each has its own.
 * Without `isAgain`, only for those without a number: they then join their kind.
 */
export function rollInitiative ({settings}, {fighters}, {isAgain = false, random = Math.random} = {}) {
	const byKind = new Map();
	const kindOf = it => settings.isRolledAlone ? it.id : `${it.side}/${it.base}`;
	if (!isAgain) for (const it of fighters) if (!it.hero && it.initiative != null) byKind.set(kindOf(it), it.initiative);
	return Object.fromEntries(fighters.filter(it => !it.hero && (isAgain || it.initiative == null)).map(it => {
		const kind = kindOf(it);
		if (!byKind.has(kind)) byKind.set(kind, roll(it.roll, random));
		return [it.id, byKind.get(kind)];
	}));
}

/** Set numbers: {id: 15}, or null for one that has none. */
export function setInitiative (encounter, {fighters}, numbers) {
	for (const [id, value] of Object.entries(numbers)) {
		const it = find(encounter, id);
		if (it.initiative === value) continue;
		it.initiative = value;
		it.tie = tieOf(fighters.find(other => other.id === id));
	}
}

/** Put one right before another, or last with null: it gets the same initiative as the one above it. */
export function moveBefore (encounter, {fighters}, id, beforeId) {
	const order = fighters.map(it => it.id).filter(it => it !== id);
	order.splice(beforeId ? order.indexOf(beforeId) : order.length, 0, id);
	const at = order.indexOf(id);
	const next = order[at - 1] ?? order[at + 1];
	if (!next) return;
	const stored = order.map(it => find(encounter, it));
	stored[at].initiative = find(encounter, next).initiative;
	const equals = stored.filter(it => it.initiative === stored[at].initiative);
	equals.forEach((it, i) => { it.tie = equals.length - i; });
}

/* ----- Turns ----- */

/** Enemies that are down don't get a turn. Characters do, for their death saves. */
export const hasTurn = it => it.side === "party" || !it.isDown;

/** Whose turn it is now, and what comes with that. Gives what to tell the DM. */
function begin (encounter, table, fighter, round, random) {
	encounter.combat = {round, turn: fighter.id};
	return renew(encounter, {...table, current: fighter}, fighter, random);
}

export function startCombat (encounter, table, {random} = {}) {
	const first = table.fighters.find(hasTurn);
	return first ? begin(encounter, table, first, 1, random) : [];
}
/** Hit points and the log stay as they are. */
export function endCombat (encounter, table) {
	if (encounter.log.length) logEvent(encounter, table, "The fight ends");
	encounter.combat = null;
	for (const it of encounter.fighters) it.initiative = null;
}

/** Who comes after whose turn it is, or before with a `step` of -1: {fighter, rounds}, with how many rounds that is further. */
function findNext ({fighters, current}, step) {
	const from = fighters.indexOf(current);
	const count = fighters.length;
	for (let i = 1; i <= count; i++) {
		const at = from + step * i;
		const fighter = fighters[((at % count) + count) % count];
		if (hasTurn(fighter)) return {fighter, rounds: Math.floor(at / count)};
	}
	return null;
}

/** Gives what to tell the DM about the new turn. */
export function nextTurn (encounter, table, {random} = {}) {
	const next = findNext(table, 1);
	return next ? begin(encounter, table, next.fighter, encounter.combat.round + next.rounds, random) : [];
}
/** Back to who was before, at most to the very first turn. What came with the turn stays: undo takes that back. */
export function previousTurn ({combat}, table) {
	const before = findNext(table, -1);
	if (before && combat.round + before.rounds >= 1) Object.assign(combat, {turn: before.fighter.id, round: combat.round + before.rounds});
	return [];
}

/** Someone leaves. If it is their turn, that goes on to the next. */
export function removeFighter (encounter, table, id) {
	if (encounter.combat?.turn === id) nextTurn(encounter, table);
	encounter.fighters = encounter.fighters.filter(it => it.id !== id);
	if (encounter.combat?.turn === id || !encounter.fighters.length) encounter.combat = null;
}
