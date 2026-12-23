/**
 * The character file. It stores what was decided, not what follows from it: build.js works that out.
 *
 *   levels   one row per level, in the order they were taken: {class: "Fighter|PHB", hp: 7}, without `hp` for the average.
 *            None at all is level 0. The class is null until one is picked.
 *   picks    what was picked for each choice, by the choice's id (see choices.js)
 *   items    null until play starts: until then, they follow from the equipment picks
 *   changes  the player's changes to features and numbers, by id: {name, sign, color, entries, uses, bonuses, note, isHidden, ...}
 *   own      features the player made or added
 *   spells   spells the player added, next to those that the class lets them pick: {ref, to}, with the class it is used with
 *   grants   proficiencies, defenses and senses the player added: {kind, name}
 *   notes    {id, title, text}
 *   buffs    buffs the player made, to turn on again (see buffs.js)
 *   creatures  mounts, and creatures the player made or changed, to bring back (see summons.js)
 *   layout   the tabs, where the cards are and how they look, once the player has changed that (see layout.js)
 *   cards    cards the player made: texts, counters, and things from elsewhere on the sheet
 *   view     how the player looks at the sheet, such as which tab is open. It isn't part of undo
 */

export const VERSION = 2;

/** The name of an entry in a character: "Fighter|PHB". A subclass goes by its short name, like everywhere on the site. */
export const refOf = ent => `${ent.name}|${ent.source}`;
export const subclassRef = ent => `${ent.shortName}|${ent.source}`;

export const newCharacter = () => ({
	type: "faleria-character",
	version: VERSION,
	id: crypto.randomUUID(),
	name: "",
	aspiration: null,
	race: null,
	background: null,
	levels: [],
	stats: {method: "points", base: {str: 8, dex: 8, con: 8, int: 8, wis: 8, cha: 8}, bonus: {}},
	picks: {},
	items: null,
	coins: {},
	state: newState(),
	changes: {},
	own: [],
	spells: [],
	grants: [],
	notes: [],
	buffs: [],
	creatures: [],
	layout: null,
	cards: [],
	view: {},
	details: {},
});

/** What changes during play. Everything that is used up counts what is spent, so that a higher maximum needs no correction. */
export const newState = () => ({damage: 0, temp: 0, deathSaves: {passed: 0, failed: 0}, hitDice: {}, slots: {}, pactSlots: 0, uses: {}, on: [], conditions: [], exhaustion: 0, concentration: null, inspiration: false, heroDice: 0, buffs: [], summons: [], marks: {}, infused: [], riding: null, moveBy: null, combat: null});

/** Changes that bring the file of an older version up to the next one, by the version they start from. */
const UPGRADES = {
	1: ({state, ...rest}) => ({...rest, state: {...state, heroDice: state?.heroDice?.left ?? 0}}),
};

/** A character from a file, brought up to date. Throws an error for the user if it isn't one. */
export function readCharacter (json) {
	if (json?.type !== "faleria-character" || !Array.isArray(json.levels)) throw new Error("This file isn't a Faleria character.");
	if (json.version > VERSION) throw new Error("This character was saved by a newer version of the app. Reload the app to update it.");
	let out = json;
	while (out.version < VERSION) out = {...UPGRADES[out.version](out), version: out.version + 1};
	const blank = newCharacter();
	return {...blank, ...out, stats: {...blank.stats, ...out.stats}, state: {...blank.state, ...out.state}};
}

/** The character's classes in the order they were taken: [{ref, level}]. */
export function classesOf (character) {
	const out = new Map();
	for (const row of character.levels) out.set(row.class, (out.get(row.class) ?? 0) + 1);
	return [...out].map(([ref, level]) => ({ref, level}));
}
