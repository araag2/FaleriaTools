/**
 * Combat, round by round. It is in `character.state.combat`, or null outside of combat:
 *   {round, initiative, spent: {action: true}, moved, dashes, log}
 * `spent` is what was used this turn, and `moved` how many feet. The log has {id, round, unit, name, note, hit, damage}; what happens to the character has no `unit`.
 */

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

export const movementOf = ({state: {combat}}, sheet) => sheet.speeds.walk.value * (1 + (combat?.dashes ?? 0));
/** Set how many feet were moved this turn. The log keeps one line for it. */
export function setMoved (character, sheet, feet) {
	const {combat} = character.state;
	combat.moved = Math.max(0, Math.min(movementOf(character, sheet), feet));
	const line = combat.log.find(it => it.round === combat.round && it.unit === "move");
	if (!combat.moved) combat.log = combat.log.filter(it => it !== line);
	else if (line) line.note = `${combat.moved} ft.`;
	else log(combat, {unit: "move", name: "Moved", note: `${combat.moved} ft.`});
}
export function dash ({state: {combat}}) { if (combat) combat.dashes++; }

/** A new turn: everything can be used again. Time passes elsewhere (see play.js). */
export function setRound ({state: {combat}}, round) {
	const isBack = round < combat.round;
	combat.round = Math.max(1, round);
	combat.dashes = 0;
	combat.moved = 0;
	combat.spent = {};
	if (isBack) for (const it of combat.log) if (it.round === combat.round && it.unit in TURN) combat.spent[it.unit] = true;
}

export function removeEntry ({state: {combat}}, id) { combat.log = combat.log.filter(it => it.id !== id); }
