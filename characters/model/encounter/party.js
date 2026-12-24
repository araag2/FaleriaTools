import {ABILITIES, DEFENSES} from "../rules.js";
import {newDeath, newFighter} from "./encounter.js";

/**
 * The party that the DM plays with, a file of its own that all encounters share: {id, name, members}. A member has numbers, not decisions, as players bring them:
 *   {id, name, player, level, ac, hp, initiative, passive, note, damage, character, more}
 * `damage` is how hurt they are between fights. As long as an encounter hasn't changed that, the damage of its fighter is null.
 * With the file of a character, `character` is its id, and `more` has {abilities, saves, skills, defenses, speed}, as in creatures.js.
 */

export const newParty = () => ({type: "faleria-party", version: 1, id: crypto.randomUUID(), name: "", members: []});
export const newMember = () => ({id: crypto.randomUUID(), name: "", player: "", level: 1, ac: 10, hp: 10, initiative: 0, passive: 10, note: "", damage: 0, character: null, more: null});
export function readParty (json) {
	if (json?.type !== "faleria-party" || !Array.isArray(json.members)) throw new Error("This file isn't a Faleria party.");
	return {...newParty(), ...json, members: json.members.map(it => ({...newMember(), ...it}))};
}

/** Add those of the party that aren't there yet. */
export function addParty (encounter, party) {
	encounter.party = party.id;
	const added = party.members.filter(({id}) => !encounter.fighters.some(it => it.hero === id)).map(it => newFighter({side: "party", hero: it.id, own: structuredClone(it), damage: null}));
	encounter.fighters.push(...added);
	return added;
}

/* ----- From the file of a character ----- */

/** What the DM needs of a character, from its sheet. */
export const memberOf = ({id, name}, {level, ac, hp, initiative, passives, abilities, saves, skills, grants, speeds}) => ({
	name: name || "Unnamed character",
	level,
	ac: ac.value,
	hp: Math.max(1, hp.value),
	initiative: initiative.value,
	passive: passives.perception.value,
	character: id,
	more: {
		abilities: Object.fromEntries(ABILITIES.map(([it]) => [it, abilities[it].score])),
		saves: Object.fromEntries(ABILITIES.map(([it]) => [it, saves[it].total.value])),
		skills: Object.fromEntries(Object.entries(skills).filter(([, it]) => it.rank > 0).map(([it, {total}]) => [it, total.value])),
		defenses: Object.fromEntries(DEFENSES.map(kind => [kind, [...new Set(grants.filter(it => it.kind === kind).map(it => it.name.toLowerCase()))].map(type => ({types: [type], note: ""}))])),
		speed: Object.entries(speeds).map(([kind, {value}]) => `${kind === "walk" ? "" : `${kind[0].toUpperCase()}${kind.slice(1)} `}${value} ft.`).join(", "),
	},
});
/** Put it in the party, or bring the one that is there up to date: the same character, or one that the DM typed in with that name. */
export function setMember (party, member) {
	const known = party.members.find(it => it.character === member.character) ?? party.members.find(it => !it.character && it.name.trim().toLowerCase() === member.name.trim().toLowerCase());
	if (known) Object.assign(known, member);
	else party.members.push({...newMember(), ...member});
}

/* ----- Between fights ----- */

/** The party as hurt as `table` has it, for the next fight. */
export const carryOver = (party, {everyone}) => ({...party,
	members: party.members.map(it => {
		const {damage = it.damage} = everyone.find(({hero}) => hero === it.id) ?? {};
		return {...it, damage: Math.min(it.hp, damage)};
	})});
export const isHurt = ({members}) => members.some(it => it.damage > 0);
/** After a long rest */
export const rested = party => ({...party, members: party.members.map(it => ({...it, damage: 0}))});
/** The same for the characters of an encounter that isn't being fought. */
export function restHeroes (encounter) {
	for (const it of encounter.fighters) if (it.hero) Object.assign(it, {damage: 0, temp: 0, death: newDeath()});
}
