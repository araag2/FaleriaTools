import {rollDice} from "../dice.js";
import {find} from "./encounter.js";
import {isLegendary} from "../creatures.js";
import {logEvent} from "./log.js";

/**
 * How often they used what they can only do so often: `fighter.used` is {key: count}. The key is the id of the part, LEGENDARY for legendary actions,
 * REACTION for the one that everyone has until their next turn, or for a spell the id of its group (see `keyOfSpell`).
 */

export const LEGENDARY = "legendary";
export const REACTION = "reaction";
/** The spells of a group share their uses, or each has its own. */
export const keyOfSpell = (part, group, spell) => `${part.id}/${group.id}${group.isEach ? `/${spell.ref ?? spell.name}` : ""}`;

export function setUsed (encounter, id, key, count) {
	const it = find(encounter, id);
	const {[key]: _, ...others} = it.used;
	it.used = count > 0 ? {...others, [key]: count} : others;
}

/** What doing a part takes, apart from the action: {key, max, by}, or null if it can be done all the time. */
export function costOf ({legendary}, part) {
	if (part.uses) return {key: part.id, max: part.uses.max, by: 1};
	if (part.unit === "lair") return {key: part.id, max: 2, by: 2}; // see lair.js
	return isLegendary(part) && legendary ? {key: LEGENDARY, max: legendary, by: part.cost ?? 1} : null;
}
/** A `cost` such as from costOf, and the reaction for what has that `unit`: a list of what to spend. */
export const allCosts = (cost, unit) => [cost, unit === "reaction" && {key: REACTION, max: 1, by: 1}].filter(Boolean);
export const canPay = ({used}, costs) => costs.every(({key, max, by}) => (used[key] ?? 0) + by <= max);
/** Once nothing is left, it stays at that: the DM decides whether it can be done all the same. */
export function spend (encounter, id, costs) {
	for (const {key, max, by} of costs) setUsed(encounter, id, key, Math.min(max, (find(encounter, id).used[key] ?? 0) + by));
}

/** Take the reaction, or give it back. */
export function toggleReaction (encounter, table, {id, used}) {
	setUsed(encounter, id, REACTION, used[REACTION] ? 0 : 1);
	logEvent(encounter, table, used[REACTION] ? "has a reaction again" : "uses a reaction", {by: id});
}
/** Give back what comes back each round. */
export const endRound = (encounter, {id}) => { for (const key of [LEGENDARY, REACTION]) setUsed(encounter, id, key, 0); };

/** At the start of its turn, a creature gets back its reaction and legendary actions, and rolls for what recharges. Gives what to tell the DM. */
export function renew (encounter, table, fighter, random) {
	if (!Object.keys(fighter.used).length) return [];
	endRound(encounter, fighter);
	return fighter.parts.filter(({id, uses}) => uses?.per === "recharge" && fighter.used[id]).map(({id, name, uses: {from}}) => {
		const {total} = rollDice("1d6", {random});
		const isBack = total >= from;
		if (isBack) setUsed(encounter, fighter.id, id, 0);
		const txt = `${name.split(" (")[0]} ${isBack ? "is back" : "isn't back yet"} (${total})`;
		logEvent(encounter, table, txt, {by: fighter.id});
		return `${fighter.name}: ${txt}.`;
	});
}
