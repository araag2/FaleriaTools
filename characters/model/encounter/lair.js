import {readRolls, toWords} from "../creature-text.js";
import {find} from "./encounter.js";
import {setUsed} from "./uses.js";

/**
 * A creature in its lair, if the DM says that it is (`fighter.isInLair`). It can have lair actions, which are for initiative 20: a turn of their own in `table.turns`.
 * The books have them as a text for a group of creatures, such as all red dragons. Newer creatures only have more legendary actions there, and more uses of some traits.
 */

/** So long can the name of one be that is only a text: "Magma erupts from a point on the ground…" */
const LONGEST = 44;
function nameFrom (txt) {
	const [first] = toWords(txt).split(/[.,:;]| that | which | \(/);
	if (first.length <= LONGEST) return first;
	// Not in the middle of a word, nor with one at the end that says nothing by itself
	return `${first.slice(0, LONGEST).replace(/\s+\S*$/, "").replace(/(?:\s+(?:an?|the|of|in|on|from|to|its?|and|with|within|around|\d+))+$/i, "")}…`;
}

const isText = it => typeof it === "string";
/** An action is a line of a list, or a text with a name. */
function findActions (it) {
	if (isText(it)) return [];
	if (it.type === "list") return it.items;
	const inside = it.entries?.flatMap(findActions) ?? [];
	return inside.length ? inside : it.name ? [it] : [];
}

/** The lair actions of a legendary group of the books, as parts like those of the creature (see creatures.js), and the `intro` before them. Null if there are none. */
export function readLair (group) {
	const all = group?.lairActions;
	if (!all) return null;
	const found = all.flatMap(findActions);
	const actions = found.length ? found : [{name: "Lair action", entries: all}];
	return {
		intro: found.length ? all.filter(isText) : [],
		parts: actions.map(it => {
			const entries = isText(it) ? [it] : it.entries ?? [it.entry].flat();
			return {name: isText(it) ? nameFrom(it) : toWords(it.name), unit: "lair", entries, ...readRolls(entries)};
		}),
	};
}

const hasMore = ({uses}) => !!uses?.inLair;
/** Whether it matters that a creature is in its lair. */
export const canBeInLair = ({lair, legendaryInLair, parts}) => !!lair || !!legendaryInLair || parts.some(hasMore);

const CREATURES = new WeakMap();
/** The creature with all that it has in its lair. */
export function asInLair (creature) {
	if (!CREATURES.has(creature)) {
		const {legendary, legendaryInLair, lair, parts, xp, xpInLair} = creature;
		CREATURES.set(creature, {
			...creature,
			legendary: legendaryInLair || legendary,
			xp: xpInLair ?? xp,
			parts: [...parts.map(it => hasMore(it) ? {...it, uses: {...it.uses, max: it.uses.inLair}} : it), ...lair?.parts ?? []],
		});
	}
	return CREATURES.get(creature);
}

/* ----- Its turn ----- */

const COUNT = 20;
/** The turn of the lair of a fighter, or null if it has none. `of` is the id of that fighter. */
export const lairTurn = ({id, name, side, picture, type, isInLair, isDown, lair}) => isInLair && lair ? {id: `${id}/lair`, of: id, isLair: true, name: `${name}’s lair`, side, picture, type, isDown, initiative: COUNT, tie: -Infinity} : null;

export function setInLair (encounter, id, isInLair) { find(encounter, id).isInLair = isInLair; }

/** An action that was used can't be used again the next round: it takes two uses, and one comes back each time that the lair has its turn. */
export function renewLair (encounter, id) {
	for (const [key, count] of Object.entries(find(encounter, id).used)) if (key.startsWith("lair/")) setUsed(encounter, id, key, count - 1);
}
/** Forget which ones were used. */
export function closeLair (encounter, id) {
	for (const key of Object.keys(find(encounter, id).used)) if (key.startsWith("lair/")) setUsed(encounter, id, key, 0);
}
