import {keptOf, rollD20} from "../dice.js";
import {leaveEffects, reachTurn} from "./effects.js";
import {find, newDeath} from "./encounter.js";
import {closeLair, renewLair, setInLair} from "./lair.js";
import {endRound, renew} from "./uses.js";
import {logEvent, logTurn, logTurnBack} from "./log.js";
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

/** Enemies that are down don't get a turn, and neither do their lairs. Characters do, for their death saves, until they are dead. */
export const hasTurn = it => !it.isDown || (it.side === "party" && !it.isDead);

/** Whose turn it is now, and what comes with that. Gives what to tell the DM. */
function begin (encounter, table, fighter, round, random) {
	encounter.combat = {round, turn: fighter.id};
	const now = {...table, current: fighter};
	logTurn(encounter, now);
	if (fighter.isLair) {
		renewLair(encounter, fighter.of);
		return [`Initiative 20: ${fighter.name} can act.`];
	}
	const isDying = !!fighter.hero && fighter.isDown && !fighter.isStable;
	return [...reachTurn(encounter, now, fighter.id, "start"), ...renew(encounter, now, fighter, random), ...isDying ? [`${fighter.name} makes a death save.`] : []];
}

export function startCombat (encounter, table, {random} = {}) {
	const first = table.turns.find(hasTurn);
	for (const {id, damage} of table.fighters) find(encounter, id).damage = damage; // those of the party are as hurt as they are now, whatever happens elsewhere
	return first ? begin(encounter, table, first, 1, random) : [];
}
/** Hit points and the log stay as they are. What only lasts for a while is over. */
export function endCombat (encounter, table) {
	if (encounter.log.length) logEvent(encounter, table, "The fight ends");
	encounter.combat = null;
	encounter.effects = encounter.effects.filter(it => !it.until && !it.isConcentration);
	encounter.checks = [];
	for (const it of encounter.fighters) {
		it.initiative = null;
		endRound(encounter, it);
		closeLair(encounter, it.id);
	}
}
/** As it was before the fight: monsters are unhurt, the party is as it was, and who came later is in reserve again. What the DM changed about monsters stays, and so do the tags. */
export function resetFight (encounter) {
	Object.assign(encounter, {combat: null, log: [], checks: [], effects: encounter.effects.filter(it => it.kind === "tag")});
	for (const it of encounter.fighters) Object.assign(it, {damage: it.hero ? null : 0, temp: 0, used: {}, initiative: null, tie: 0, isReserve: it.isReserve || it.hasCome, hasCome: false, begun: [], death: newDeath()});
}
/** Whether there is something to reset. */
export const isTouched = ({combat, log, effects, fighters}) => !!combat || log.length > 0 || effects.some(it => it.kind !== "tag") || fighters.some(it => it.damage || it.temp || it.hasCome || Object.keys(it.used).length);

/** Who comes after whose turn it is, or before with a `step` of -1: {fighter, rounds, skipped}, with how many rounds that is further, and who was left out. */
function findNext ({turns, current}, step) {
	const from = turns.indexOf(current);
	const count = turns.length;
	const skipped = [];
	for (let i = 1; i <= count; i++) {
		const at = from + step * i;
		const fighter = turns[((at % count) + count) % count];
		if (hasTurn(fighter)) return {fighter, rounds: Math.floor(at / count), skipped};
		skipped.push(fighter);
	}
	return null;
}

/** Who is next, or null if that is nobody else. */
export function upNext (table) {
	const {fighter} = (table.current && findNext(table, 1)) ?? {};
	return fighter && fighter !== table.current ? fighter : null;
}

/** Gives what to tell the DM about the new turn. */
export function nextTurn (encounter, table, {random} = {}) {
	const next = findNext(table, 1);
	if (!next) return [];
	const {current} = table;
	const news = current ? reachTurn(encounter, table, current.id, "end") : [];
	// What lasts until the turn of one that is down ends all the same
	for (const {id} of next.skipped) news.push(...reachTurn(encounter, table, id, "start"), ...reachTurn(encounter, table, id, "end"));
	return [...news, ...begin(encounter, table, next.fighter, encounter.combat.round + next.rounds, random)];
}
/** Back to who was before, at most to the very first turn. What came with the turn stays: undo takes that back. */
export function previousTurn (encounter, table) {
	const {combat} = encounter;
	const before = findNext(table, -1);
	if (!before || combat.round + before.rounds < 1) return [];
	Object.assign(combat, {turn: before.fighter.id, round: combat.round + before.rounds});
	logTurnBack(encounter, {...table, current: before.fighter});
	return [];
}

/** Some aren't in the order of turns any more. If it is their turn, that goes on to the next. */
function leaveTurns (encounter, {current, turns, ...table}, isGone) {
	if (!current || !isGone(current)) return;
	nextTurn(encounter, {...table, current, turns: turns.filter(it => it === current || !isGone(it))});
	if (encounter.combat.turn === current.id) encounter.combat = null;
}
const isOf = id => it => it.id === id || it.of === id;
export function removeFighter (encounter, table, id) {
	leaveTurns(encounter, table, isOf(id));
	leaveEffects(encounter, table, id);
	encounter.fighters = encounter.fighters.filter(it => it.id !== id);
}

/** A creature is in its lair, or it isn't. */
export function moveToLair (encounter, table, id, isInLair) {
	if (!isInLair) leaveTurns(encounter, table, it => it.isLair && it.of === id);
	setInLair(encounter, id, isInLair);
	closeLair(encounter, id);
}

/* ----- Reserve ----- */

/** Some come into the fight. They need an initiative then: see rollInitiative. */
export function bringIn (encounter, table, ids) {
	for (const id of ids) Object.assign(find(encounter, id), {isReserve: false, hasCome: !!encounter.combat});
	if (encounter.combat) for (const id of ids) logEvent(encounter, table, "joins the fight", {by: id});
}
export function keepInReserve (encounter, table, id) {
	leaveTurns(encounter, table, isOf(id));
	Object.assign(find(encounter, id), {isReserve: true, hasCome: false, initiative: null});
}
