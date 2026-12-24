import {find, newDeath} from "./encounter.js";
import {logEvent} from "./log.js";

/** Death saving throws of the players' characters, in `fighter.death`: {passed, failed}. With three of one kind, they are stable or dead. */

export const ENOUGH = 3;

const WORDS = {passed: "is stable", failed: "dies"};
/** The DM says how many saves of a `kind` there are: "passed" or "failed". */
export function setDeath (encounter, table, id, kind, count) {
	const it = find(encounter, id);
	if (it.death[kind] < ENOUGH && count >= ENOUGH) logEvent(encounter, table, WORDS[kind], {by: id});
	it.death = {...it.death, [kind]: Math.min(ENOUGH, count)};
}

/** Damage to one that is down is a failure, and a critical hit two. If as much as all its hit points is left over, it dies at once. Gives whether it does. */
export function hurtDying (encounter, {id, hp, left, temp, isDown, isStable, isDead, death}, {amount, isCritical}) {
	const isTooMuch = amount - temp - left >= hp;
	if (isDead || (!isDown && !isTooMuch)) return false;
	const {passed, failed} = isStable ? newDeath() : death;
	const now = isTooMuch ? ENOUGH : Math.min(ENOUGH, failed + (isCritical ? 2 : 1));
	find(encounter, id).death = {passed, failed: now};
	return now >= ENOUGH;
}
