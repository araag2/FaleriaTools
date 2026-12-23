import {logEvent} from "./round.js";
import {takeAll} from "./slots.js";

/**
 * What stays with the character for a while: buffs, and the creatures it summoned. Both have
 *   {id, name, spell, left, isMine}
 * `spell` is where it comes from, or null if that isn't a spell. `left` is how many rounds it still lasts, or null until the player ends it.
 * `isMine` is one that ends with the character's own concentration.
 */
const LISTS = {buffs: "ends", summons: "is gone"};
const allOf = ({state}) => Object.keys(LISTS).flatMap(list => state[list].map(it => ({list, it})));

/** The spell it comes from. A buff has its name, unless it says something else. */
export const spellNameOf = ({name, spell}) => spell === null ? null : spell ?? name;

const ROUNDS = {round: 1, turn: 1, minute: 10, hour: 600, day: 14400};
/** How many rounds a spell lasts, or null if the books don't say. */
export function roundsOf (spell) {
	const [{duration} = {}] = spell?.duration ?? [];
	return duration ? (ROUNDS[duration.type] ?? 0) * (duration.amount ?? 1) || null : null;
}
const count = (value, unit) => `${value} ${unit}${value === 1 ? "" : "s"}`;
/** "10 rounds", "10 minutes", "8 hours" */
export function describeRounds (rounds) {
	if (rounds == null) return "";
	if (rounds <= 10) return count(rounds, "round");
	return rounds < 600 ? count(Math.ceil(rounds / 10), "minute") : count(Math.ceil(rounds / 600), "hour");
}

function remove (character, {list, it}) {
	character.state[list] = character.state[list].filter(other => other !== it);
	if (list !== "summons") return;
	if (character.state.riding === it.id) character.state.riding = null;
	takeAll(character, it);
	// A mount, or a creature of the player's own, can come back. A spell brings its own again
	if (it.isOwn || (it.isMount && !it.spell)) character.creatures = [{...it, members: []}, ...character.creatures.filter(other => other.name !== it.name)];
}

/** End a buff, or send a creature away. If it was the last one of a spell the character concentrates on, that ends as well. */
export function end (character, id) {
	const {state} = character;
	const found = allOf(character).find(({it}) => it.id === id);
	if (!found) return;
	remove(character, found);
	const {it, list} = found;
	if (it.isMine && state.concentration === spellNameOf(it) && !state[list].some(other => other.isMine && spellNameOf(other) === state.concentration)) state.concentration = null;
	logEvent(character, it.isForm ? `No longer in the form of ${it.name}` : `${it.name} ${LISTS[list]}`);
}

/** Stop concentrating, which also ends what the character cast on itself or summoned with it. */
export function endConcentration (character) {
	const {state} = character;
	const {concentration} = state;
	if (!concentration) return;
	state.concentration = null;
	for (const found of allOf(character)) if (found.it.isMine && spellNameOf(found.it) === concentration) remove(character, found);
	logEvent(character, `Concentration on ${concentration} ends`);
}

/** Time passes, in rounds. Gives the names of what ended. */
export function passRounds (character, rounds) {
	const lasting = allOf(character).map(({it}) => it).filter(it => it.left != null);
	const over = lasting.filter(it => it.left <= rounds);
	for (const it of over) end(character, it.id);
	for (const it of lasting) it.left -= rounds;
	return over.map(it => it.name);
}
