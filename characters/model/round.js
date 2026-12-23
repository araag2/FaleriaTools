/**
 * Combat, round by round. It is in `character.state.combat`, or null outside of combat:
 *   {round, initiative, spent: {action: true}, moved, dashes, log}
 * `spent` is what was used this turn, and `moved` how many feet. The log has {id, round, unit, name, note, hit, damage}; what happens to the character has no `unit`.
 */

import {Total} from "./bonuses.js";
import {speedsOf} from "./shape.js";

/** What a turn has one of. Everything else can be done as often as there are uses for it. */
export const TURN = {action: "Action", bonus: "Bonus action", reaction: "Reaction"};

const MAX_LOG = 400;

export function startCombat ({state}, initiative = null) { state.combat = {round: 1, initiative, spent: {}, moved: 0, dashes: 0, log: []}; }
export function endCombat ({state}) { state.combat = null; }

function log (combat, entry) {
	combat.log.push({id: crypto.randomUUID(), round: combat.round, ...entry});
	if (combat.log.length > MAX_LOG) combat.log.shift();
}

/** Something the character does with its action or the like: "Longsword". Nothing is kept outside of combat. */
export function act ({state: {combat}}, {unit, name, note = ""}) {
	if (!combat) return;
	if (unit in TURN) combat.spent[unit] = true;
	log(combat, {unit, name, note});
}

/** Something that happens to the character. */
export function logEvent ({state: {combat}}, name) { if (combat) log(combat, {unit: null, name}); }

const lastOf = (combat, name) => combat?.log.findLast(it => it.round === combat.round && it.unit && it.name === name);
/** What the dice said about the last thing with this name: {hit: 17} or {damage: 9, type: "fire"}. */
export function addResult ({state: {combat}}, name, result) { Object.assign(lastOf(combat, name) ?? {}, result); }
export const isInRound = ({state: {combat}}, name) => !!lastOf(combat, name);

/** Mark the action and the like as used, or give it back. */
export function setSpent ({state: {combat}}, unit, isSpent) {
	if (isSpent) combat.spent[unit] = true;
	else delete combat.spent[unit];
}

/** The mount that the character rides, or null. */
export const riddenBy = ({state}) => state.summons.find(it => it.isMount && it.id === state.riding) ?? null;
/**
 * Get on a mount, or off with null. The mount has its own movement, all of it. Getting on or off takes half of the character's:
 * what it moved before it got on is kept in `combat.before`.
 */
export function ride (character, sheet, id) {
	const {state} = character;
	const {combat} = state;
	const before = riddenBy(character);
	state.riding = id;
	const now = riddenBy(character);
	if (!now && !before) return;
	logEvent(character, now ? `Riding ${now.name}` : `Off ${before.name}`);
	if (!combat) return;
	const half = Math.floor(sheet.speeds.walk.value / 2);
	const own = (before ? combat.before ?? 0 : combat.moved) + half;
	combat.before = now ? own : null;
	combat.moved = now ? 0 : Math.min(movementOf(character, sheet), own);
}
/** The speeds that count now, as totals {walk, fly}: the character's own, or those of the mount it rides. */
export function speedsNow (character, sheet) {
	const mount = riddenBy(character);
	if (!mount) return sheet.speeds;
	return {walk: sheet.gear[mount.id].speed, ...Object.fromEntries(Object.entries(speedsOf(mount.speed)).filter(([kind]) => kind !== "walk").map(([kind, feet]) => [kind, new Total([mount.name, feet])]))};
}
/** How it moves, as the player chose: "walk", "fly" and so on. */
export const wayToMove = ({state}, speeds) => state.moveBy in speeds ? state.moveBy : "walk";
export function setWayToMove ({state}, kind) { state.moveBy = kind; }

/** How many feet the character can move this turn. */
export function movementOf (character, sheet) {
	const speeds = speedsNow(character, sheet);
	return speeds[wayToMove(character, speeds)].value * (1 + (character.state.combat?.dashes ?? 0));
}
/** Set how many feet were moved this turn. The log keeps one line for it. */
export function setMoved (character, sheet, feet) {
	const {combat} = character.state;
	combat.moved = Math.max(0, Math.min(movementOf(character, sheet), feet));
	const mount = riddenBy(character);
	const name = mount ? `${mount.name} moved` : "Moved";
	const line = combat.log.find(it => it.round === combat.round && it.unit === "move" && it.name === name);
	if (!combat.moved) combat.log = combat.log.filter(it => it !== line);
	else if (line) line.note = `${combat.moved} ft.`;
	else log(combat, {unit: "move", name, note: `${combat.moved} ft.`});
}
export function dash ({state: {combat}}) { if (combat) combat.dashes++; }

/** A new turn: everything can be used again. Time passes elsewhere (see play.js). */
export function setRound ({state: {combat}}, round) {
	const isBack = round < combat.round;
	combat.round = Math.max(1, round);
	combat.dashes = 0;
	combat.moved = 0;
	combat.before = null;
	combat.spent = {};
	if (isBack) for (const it of combat.log) if (it.round === combat.round && it.unit in TURN) combat.spent[it.unit] = true;
}

export function removeEntry ({state: {combat}}, id) { combat.log = combat.log.filter(it => it.id !== id); }
