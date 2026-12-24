import {addCreatures, find, newEncounter} from "../model/encounter/encounter.js";
import {addParty, newMember, newParty} from "../model/encounter/party.js";
import {books} from "./site.mjs";
import {buildEncounter} from "../model/encounter/build.js";
import {readCreature} from "../model/creatures.js";
import {readLair} from "../model/encounter/lair.js";
import {withChanges} from "../model/encounter/monster.js";

/** An encounter to test with: two characters, and creatures of the books. */

await Promise.all([books.pLoadCreatures(), books.pLoad("legendaryGroup")]);

/** Dice that fall as told: dice(20, [17, 4]) gives a 17 and then a 4 on d20s. */
export const dice = (faces, values) => { let i = 0; return () => (values[i++ % values.length] - 1) / faces + 0.0001; };

export const party = Object.assign(newParty(), {members: [{...newMember(), id: "mira", name: "Mira", ac: 16, hp: 30, initiative: 3}, {...newMember(), id: "tomas", name: "Tomas", ac: 18, hp: 44}]});

export const creatureOf = ref => readCreature(books.creature(ref));
export const getEntry = ({ref, own}) => own ?? books.creature(ref);
const known = new WeakMap();
/** As in session.js: with its lair, and read once. */
function lived (ent, changes) {
	const key = Object.keys(changes).length ? changes : ent;
	if (!known.has(key)) known.set(key, {...readCreature(withChanges(ent, changes)), lair: readLair(books.groupOf(ent))});
	return known.get(key);
}
export const getCreature = fighter => {
	const ent = getEntry(fighter);
	return ent && lived(ent, fighter.changes);
};
export const see = encounter => buildEncounter(encounter, {getCreature, party});

/** An encounter to play with, of kinds such as ["Goblin|MM", 3]. `of(name)` finds one in it as built, and `stored(name)` as stored. */
export function start (...kinds) {
	const encounter = newEncounter();
	addParty(encounter, party);
	for (const [ref, count = 1] of kinds) addCreatures(encounter, {ref, count});
	const of = name => see(encounter).fighters.find(it => it.name === name);
	const stored = name => find(encounter, of(name).id);
	const names = () => see(encounter).fighters.map(it => it.name).join(", ");
	return {encounter, of, stored, names};
}
export const partOf = (fighter, name) => fighter.parts.find(it => it.name.startsWith(name));
