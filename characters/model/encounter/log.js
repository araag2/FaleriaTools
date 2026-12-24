/**
 * What happened in the fight, in `encounter.log`. An entry is one of
 *   {id, round, turn, by, roll, results}  a roll, and what it did to its targets: [{id, name, verdict, save, amount, isDown}]. It has the id of the roll.
 *   {id, round, turn, by, text}           anything else. With `isNote`, the DM wrote it
 *   {id, round, turn, isTurn}             a turn that begins, so that those are there in which nothing happens
 * `turn` is whose turn it was and `by` who did it, both as {id, name} or null, so that the log can still be read once they are gone.
 */

/** So that a long campaign doesn't slow down the page. Some are dropped at once, as each time the whole list moves. */
const MOST = 600;
const DROPPED = 150;

const nameOf = it => it ? {id: it.id, name: it.name} : null;

function write (encounter, {fighters, reserve = [], current}, {by = null, ...entry}) {
	const {log, combat} = encounter;
	log.push({round: combat?.round ?? null, turn: nameOf(current), by: nameOf([...fighters, ...reserve].find(it => it.id === by)), ...entry});
	if (log.length > MOST) log.splice(0, DROPPED);
}

/** Write a roll, or bring its entry up to date once it has targets. */
export function logRoll (encounter, table, roll, results = []) {
	const known = encounter.log.find(it => it.id === roll.id);
	if (known) Object.assign(known, {roll, results});
	else write(encounter, table, {id: roll.id, by: roll.by, roll, results});
}

export const logEvent = (encounter, table, text, more = {}) => write(encounter, table, {id: crypto.randomUUID(), text, ...more});

export const logTurn = (encounter, table) => write(encounter, table, {id: crypto.randomUUID(), isTurn: true});
/** Back to the turn that `table` has now. If nothing happened in the one before that, it is as if it never began. */
export function logTurnBack (encounter, table) {
	if (encounter.log.at(-1)?.isTurn) encounter.log.pop();
	if (encounter.log.at(-1)?.turn?.id !== table.current.id) logTurn(encounter, table);
}

/** Dice that nobody was hit by, and notes, change nothing in the fight. A roll that `isUse` spent something. */
const isHarmless = it => it.isNote || (!!it.roll && !it.roll.isUse && !it.results.length);

/** The log after undo, `before` being the one from then: what changed nothing is still there. */
export function keepHarmless (before, now) {
	const kept = new Map(now.filter(isHarmless).map(it => [it.id, it]));
	const log = before.map(it => {
		const own = kept.get(it.id);
		kept.delete(it.id);
		return own ?? it;
	});
	return [...log, ...kept.values()];
}
