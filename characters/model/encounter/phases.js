import {find} from "./encounter.js";
import {logEvent} from "./log.js";

/**
 * What a boss does once it is hurt enough, in `fighter.phases`: {id, name, at, hp, note}. It begins when the fighter has `at` hit points left or fewer.
 * With `hp`, it then has that many, all of them: damage beyond that is gone. `fighter.begun` are the ids of those that have begun.
 * A mythic creature brings one of its own from its trait (see creatures.js), which comes last.
 */

export const newPhase = (more = {}) => ({id: crypto.randomUUID(), name: "", at: 0, hp: null, note: "", ...more});
/** One more after `phases`, at half of what is left then. */
export const phaseAfter = (phases, hp) => newPhase({at: Math.floor(Math.min(hp, ...phases.map(it => it.at)) / 2)});
export function setPhases (encounter, ids, phases) {
	for (const id of ids) find(encounter, id).phases = phases.map(it => ({...it}));
}

/** All of a fighter, in the order in which they come, each with whether it `isBegun`. */
export function phasesOf ({phases, begun, isMinion}, {mythic = null}) {
	if (isMinion) return [];
	const own = Array.from({length: mythic?.times ?? 0}, (_, i) => ({id: `mythic/${i + 1}`, at: 0, note: "", ...mythic}));
	const all = [...phases.toSorted((a, b) => b.at - a.at), ...own];
	return all.map((it, i) => ({...it, name: it.name || `Phase ${i + 2}`, isBegun: begun.includes(it.id)}));
}
/** The one that comes next, or undefined after the last. */
export const nextPhase = ({phases}) => phases.find(it => !it.isBegun);

function start (stored, {parts}, {id, hp, isRenewed}) {
	stored.begun = [...stored.begun, id];
	if (hp) stored.damage = 0;
	if (!isRenewed) return;
	const back = parts.filter(({name, uses}) => uses?.per === "recharge" || name.startsWith("Legendary Resistance")).map(it => it.id);
	stored.used = Object.fromEntries(Object.entries(stored.used).filter(([key]) => !back.includes(key)));
}

/** After damage: begin those that `fighter` reached, and give them. */
export function reachPhases (encounter, fighter) {
	const stored = find(encounter, fighter.id);
	const reached = [];
	for (const it of fighter.phases) {
		if (it.isBegun) continue;
		if (fighter.hp - stored.damage > it.at) break;
		start(stored, fighter, it);
		reached.push(it);
		if (it.hp) break;
	}
	return reached;
}

/** The DM begins the next one, or takes the last one back. */
export function beginPhase (encounter, table, fighter) {
	const it = nextPhase(fighter);
	start(find(encounter, fighter.id), fighter, it);
	logEvent(encounter, table, `begins ${it.name}`, {by: fighter.id});
}
export function leavePhase (encounter, {id, phases}) {
	const last = phases.findLast(it => it.isBegun).id;
	const stored = find(encounter, id);
	stored.begun = stored.begun.filter(it => it !== last);
}
