/**
 * The encounter file. Like a character, it stores what was decided, and build.js works out the rest.
 *
 *   fighters  everyone in it: {id, side, name, nth, ref, own, hero, changes, damage, temp, initiative, tie}
 *     `side` is "party", "ally" or "foe".
 *     A creature of the books has its `ref`, "Goblin|MM", and `nth` tells several of a kind apart. `name` is only there if the DM gave it one.
 *     One that the DM typed in is in `own`, as in creatures.js. A player's character has its id in the party as `hero`, and a copy in `own`, for when it leaves the party.
 *     `changes` are the DM's own numbers for it: {hp, ac}.
 *     `initiative` is null until there is one. Among equals, the higher `tie` goes first.
 *   party     the id of the party that plays it
 *   combat    null until it starts: {round, turn}, with the id of whose turn it is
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
	party: null,
	fighters: [],
	combat: null,
	log: [],
	settings: {},
	view: {},
});

const WRONG = "This file isn't a Faleria encounter.";
/** An encounter from a file, brought up to date. Throws an error for the user if it isn't one. */
export function readEncounter (json) {
	if (json?.type !== "faleria-encounter" || !Array.isArray(json.fighters)) throw new Error(WRONG);
	if (json.version > VERSION) throw new Error("This encounter was saved by a newer version of the app. Reload the app to update it.");
	return {...newEncounter(), ...json, fighters: json.fighters.map(it => ({...newFighter(), ...it}))};
}

export const newFighter = (more = {}) => ({id: crypto.randomUUID(), side: "foe", name: null, nth: 1, ref: null, own: null, hero: null, changes: {}, damage: 0, temp: 0, initiative: null, tie: 0, ...more});

export const find = ({fighters}, id) => fighters.find(it => it.id === id);

/** Add creatures of the books, or one's own: `more` is {ref} or {own}. Gives the new ones. */
export function addCreatures (encounter, {count = 1, ...more}) {
	const isSame = it => more.ref ? it.ref === more.ref : it.own?.name === more.own.name && !it.hero;
	const last = Math.max(0, ...encounter.fighters.filter(isSame).map(it => it.nth));
	const added = Array.from({length: count}, (_, i) => newFighter({...structuredClone(more), nth: last + i + 1}));
	encounter.fighters.push(...added);
	return added;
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
