import {logEvent} from "./log.js";
import {sentence} from "../rules.js";

/**
 * What works on fighters for a while, and the DM's own tags, in `encounter.effects`:
 *   {id, kind, name, level, color, note, on, from, isConcentration, until, save}
 *   `kind` is "condition" (the name is then its id, such as "prone"), "effect", or "tag" for one of the DM's own, which stays after the fight. `level` is for exhaustion.
 *   `on` are the ids of those that have it. There can be none, for a spell that somebody only concentrates on.
 *   `from` is the id of who caused it, or null. With `isConcentration`, it ends once they lose that.
 *   `until` is {of, at, left}: it ends after `left` more times that the turn of the fighter `of` reaches its `at`, "start" or "end". Or null, until the DM ends it.
 *   `save` is {ability, dc}, to try again at the end of each of their turns, or null.
 *
 * `encounter.checks` are the saving throws that this asks for: {id, of, effect, ability, dc, isConcentration}. The first who has one says what came of it with `answer`.
 */

/** Whoever has one of these can't concentrate. */
const HELPLESS = ["incapacitated", "paralyzed", "petrified", "stunned", "unconscious"];

export const newEffect = (more = {}) => ({id: crypto.randomUUID(), kind: "effect", name: "", level: null, color: "", note: "", on: [], from: null, isConcentration: false, until: null, save: null, ...more});
export const findEffect = ({effects}, id) => effects.find(it => it.id === id);
export const concentrationOf = ({effects}, id) => effects.find(it => it.isConcentration && it.from === id) ?? null;
/** What shows with a fighter: what is on it, and what it concentrates on. */
export const effectsOf = ({effects}, id) => effects.filter(it => it.on.includes(id) || (it.isConcentration && it.from === id));

/** "Prone", "Exhaustion 2" */
export const labelOf = ({kind, name, level}) => `${kind === "condition" ? sentence(name) : name}${level ? ` ${level}` : ""}`;

function forget (encounter, id) {
	encounter.effects = encounter.effects.filter(it => it.id !== id);
	encounter.checks = encounter.checks.filter(it => it.effect !== id);
}
/** It is over for everyone. Gives what to tell the DM. */
export function endEffect (encounter, table, id) {
	const it = findEffect(encounter, id);
	if (!it) return [];
	forget(encounter, id);
	const txt = `${labelOf(it)} ends`;
	if (it.kind !== "tag") logEvent(encounter, table, txt, {by: it.from ?? it.on[0]});
	return [`${txt}.`];
}
export function endConcentration (encounter, table, id) {
	const it = concentrationOf(encounter, id);
	return it ? endEffect(encounter, table, it.id) : [];
}
const isHelpless = ({effects}, id) => effects.some(it => it.kind === "condition" && HELPLESS.includes(it.name) && it.on.includes(id));

/** What follows from a change of an effect: nobody concentrates on two things, or while helpless. */
function settle (encounter, table, effect) {
	if (!effect.from) effect.isConcentration = false;
	for (const it of encounter.effects.filter(it => effect.isConcentration && it !== effect && it.isConcentration && it.from === effect.from)) endEffect(encounter, table, it.id);
	for (const id of effect.on) if (isHelpless(encounter, id)) endConcentration(encounter, table, id);
}

/** Put something on some of them. A condition or tag that others have already gets them as well. */
export function addEffect (encounter, table, more) {
	const effect = newEffect(more);
	const same = encounter.effects.find(it => it.kind !== "effect" && it.kind === effect.kind && it.name === effect.name && it.color === effect.color && !it.level && !it.until && !effect.until && !it.save && !it.isConcentration);
	if (same) {
		same.on = [...new Set([...same.on, ...effect.on])];
		settle(encounter, table, same);
		return same;
	}
	encounter.effects.push(effect);
	settle(encounter, table, effect);
	return effect;
}
export function changeEffect (encounter, table, id, more) {
	const effect = Object.assign(findEffect(encounter, id), more);
	settle(encounter, table, effect);
}
/** One of them doesn't have it any more. Once nobody has it, it is over, unless somebody still concentrates on it. */
export function takeEffect (encounter, table, id, fighterId) {
	const effect = findEffect(encounter, id);
	effect.on = effect.on.filter(it => it !== fighterId);
	encounter.checks = encounter.checks.filter(it => it.effect !== id || it.of !== fighterId || it.isConcentration);
	if (!effect.on.length && !effect.isConcentration) forget(encounter, id);
}

/** Someone leaves the fight. */
export function leaveEffects (encounter, table, id) {
	endConcentration(encounter, table, id);
	for (const it of encounter.effects.filter(it => it.on.includes(id))) takeEffect(encounter, table, it.id, id);
	for (const it of encounter.effects) {
		if (it.from === id) it.from = null;
		if (it.until?.of === id) it.until = null;
	}
	encounter.checks = encounter.checks.filter(it => it.of !== id);
}

/* ----- Time passes ----- */

/** The turn of a fighter starts or ends. Gives what to tell the DM. */
export function reachTurn (encounter, table, id, at) {
	const news = [];
	for (const it of [...encounter.effects]) {
		if (at === "end" && it.save && it.on.includes(id)) ask(encounter, {of: id, effect: it.id, ...it.save});
		if (it.until?.of !== id || it.until.at !== at) continue;
		if (it.until.left > 1) it.until = {...it.until, left: it.until.left - 1};
		else news.push(...endEffect(encounter, table, it.id));
	}
	return news;
}

/* ----- Saving throws that they ask for ----- */

/** For the same thing, only the harder one is asked for. */
function ask (encounter, check) {
	const known = encounter.checks.find(it => it.of === check.of && it.effect === check.effect);
	if (known) known.dc = Math.max(known.dc, check.dc);
	else encounter.checks.push({id: crypto.randomUUID(), isConcentration: false, ...check});
}
/** Whoever concentrates and takes damage has to make a save. Whoever drops loses it. */
export function shakeConcentration (encounter, table, id, {amount, isDown}) {
	const effect = concentrationOf(encounter, id);
	if (!effect) return;
	if (isDown) endEffect(encounter, table, effect.id);
	else ask(encounter, {of: id, effect: effect.id, ability: "con", dc: Math.max(10, Math.floor(amount / 2)), isConcentration: true});
}
/** What came of a check: concentration is lost with a failure, and anything else is over with a success. Gives what to tell the DM. */
export function answer (encounter, table, checkId, isSaved) {
	const {of, effect: id, isConcentration} = encounter.checks.find(it => it.id === checkId);
	const effect = findEffect(encounter, id);
	encounter.checks = encounter.checks.filter(it => it.id !== checkId);
	if (isConcentration) return isSaved ? [] : endEffect(encounter, table, id);
	if (!isSaved) return [];
	logEvent(encounter, table, `is free of ${labelOf(effect)}`, {by: of});
	takeEffect(encounter, table, id, of);
	return [`${table.fighters.find(it => it.id === of)?.name} is free of ${labelOf(effect)}.`];
}
