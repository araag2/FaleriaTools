import {cleanPath, cleanTags} from "./library.js";
import {newEntry, setArmor, setHitPoints, withChanges} from "./monster.js";

/**
 * The encounter file. Like a character, it stores what was decided, and build.js works out the rest.
 *
 *   fighters  everyone in it: {id, side, name, nth, ref, own, hero, changes, damage, temp, initiative, tie, used, isReserve, hasCome}
 *     `side` is "party", "ally" or "foe".
 *     A creature of the books has its `ref`, "Goblin|MM", and `nth` tells several of a kind apart. `name` is only there if the DM gave it one.
 *     One that the DM typed in is in `own`, as a book entry. A player's character has its id in the party as `hero`, and a copy in `own`, for when it leaves the party.
 *     `changes` are the parts of its book entry that the DM changed: see monster.js. It is always replaced, never changed itself.
 *     `used` says how often it used what: see uses.js.
 *     `initiative` is null until there is one. Among equals, the higher `tie` goes first.
 *     One that `isReserve` isn't in the fight yet. `hasCome` tells that it was in reserve when the fight started.
 *     A minion (`isMinion`) drops with any damage. `phases` are those of a boss, and `begun` the ids of those that have begun: see phases.js. `death` are death saves: see death.js. `isInLair` is for what a creature only has there: see lair.js.
 *   folder    where the DM keeps it, and `tags`: see library.js
 *   party     the id of the party that plays it
 *   combat    null until it starts: {round, turn}, with the id of whose turn it is
 *   effects   conditions, spells and tags, and `checks`, the saving throws that they ask for: see effects.js
 *   log       what happened: see log.js
 *   settings  {isRolledAlone, isHpRolled}: initiative for each creature instead of each kind, and rolled hit points
 *   view      how the DM looks at it. It isn't part of undo
 */

export const VERSION = 1;

export const newEncounter = () => ({
	type: "faleria-encounter",
	version: VERSION,
	id: crypto.randomUUID(),
	name: "",
	folder: "",
	tags: [],
	party: null,
	fighters: [],
	combat: null,
	effects: [],
	checks: [],
	log: [],
	settings: {},
	view: {},
});

const WRONG = "This file isn't a Faleria encounter.";
/** An encounter from a file, brought up to date. Throws an error for the user if it isn't one. */
export function readEncounter (json) {
	if (json?.type !== "faleria-encounter" || !Array.isArray(json.fighters)) throw new Error(WRONG);
	if (json.version > VERSION) throw new Error("This encounter was saved by a newer version of the app. Reload the app to update it.");
	return {...newEncounter(), ...json, folder: cleanPath(json.folder), tags: cleanTags(json.tags), fighters: json.fighters.map(readFighter)};
}

export const newDeath = () => ({passed: 0, failed: 0});
export const newFighter = (more = {}) => ({id: crypto.randomUUID(), side: "foe", name: null, nth: 1, ref: null, own: null, hero: null, changes: {}, damage: 0, temp: 0, initiative: null, tie: 0, used: {}, isReserve: false, hasCome: false, isInLair: false, isMinion: false, phases: [], begun: [], death: newDeath(), ...more});
/** The first version had only numbers as `changes`, and as hit points of one's own creatures. */
function readFighter (json) {
	const it = newFighter(json);
	const {hp, ac} = it.changes;
	if (typeof hp === "number") it.changes = {...setHitPoints(hp), ...setArmor(ac)};
	if (!it.hero && typeof it.own?.hp === "number") it.own = newEntry({...it.own, initiative: it.own.initiative?.bonus, type: "humanoid"});
	return it;
}

export const find = ({fighters}, id) => fighters.find(it => it.id === id);

/** Those of a kind are the same creature with the same name. */
const kindOf = ({ref, own, name, hero}) => hero ?? `${ref ?? own?.name}/${name ?? ""}`;
export const ofItsKind = ({fighters}, fighter) => fighters.filter(it => kindOf(it) === kindOf(fighter));
const lastOf = (encounter, fighter) => Math.max(0, ...ofItsKind(encounter, fighter).map(it => it.nth));

/** Add creatures of the books, or one's own: `more` is {ref} or {own}, and what else is known of them. Gives the new ones. */
export function addCreatures (encounter, {count = 1, ...more}) {
	const last = lastOf(encounter, more);
	const added = Array.from({length: count}, (_, i) => newFighter({...structuredClone(more), nth: last + i + 1}));
	encounter.fighters.push(...added);
	return added;
}

/** More of one, with its name, its tags and all that the DM changed, but unhurt. */
export function duplicate (encounter, id, count = 1) {
	const {side, name, ref, own, changes, isReserve, isInLair, isMinion, phases} = find(encounter, id);
	const added = addCreatures(encounter, {count, side, name, ref, own, changes, isReserve, isInLair, isMinion, phases});
	for (const it of encounter.effects) if (it.kind === "tag" && it.on.includes(id)) it.on.push(...added.map(one => one.id));
	return added;
}

const isSame = (a, b) => JSON.stringify(a) === JSON.stringify(b);
/**
 * Change what some of them are. `fn(ent)` gives what is different from the entry that one has so far, as in monster.js, and `getEntry(fighter)` is the original one.
 * What is as in the original again is no change any more.
 */
export function changeMonsters (encounter, ids, getEntry, fn) {
	for (const it of ids.map(id => find(encounter, id))) {
		const original = getEntry(it);
		const changes = {...it.changes, ...fn(withChanges(original, it.changes))};
		it.changes = Object.fromEntries(Object.entries(changes).filter(([key, val]) => !isSame(val, original[key])));
	}
}

/** Minions drop with any damage. Those that become one, or stop being one, are unhurt. */
export function setMinion (encounter, ids, isMinion) {
	for (const id of ids) Object.assign(find(encounter, id), {isMinion, damage: 0, temp: 0});
}

/** Give one a name, or with null its usual one. */
export function rename (encounter, id, name) {
	const it = find(encounter, id);
	if (it.name === name) return;
	const nth = lastOf(encounter, {...it, name}) + 1;
	Object.assign(it, {name, nth});
}

/** Add those of the party that aren't there yet. */
export function addParty (encounter, party) {
	encounter.party = party.id;
	const added = party.members.filter(({id}) => !encounter.fighters.some(it => it.hero === id)).map(it => newFighter({side: "party", hero: it.id, own: structuredClone(it)}));
	encounter.fighters.push(...added);
	return added;
}

/** The party that the DM plays with: {id, name, members: [{id, name, player, level, ac, hp, initiative, passive, note}]}. Characters have numbers, not decisions, as players bring them. */
export const newParty = () => ({type: "faleria-party", version: 1, id: crypto.randomUUID(), name: "", members: []});
export const newMember = () => ({id: crypto.randomUUID(), name: "", player: "", level: 1, ac: 10, hp: 10, initiative: 0, passive: 10, note: ""});
export function readParty (json) {
	if (json?.type !== "faleria-party" || !Array.isArray(json.members)) throw new Error("This file isn't a Faleria party.");
	return {...newParty(), ...json, members: json.members.map(it => ({...newMember(), ...it}))};
}
