import {classesOf} from "./character.js";
import {ABILITIES, spellLevelName} from "./rules.js";

/**
 * Levels of classes: the rows of `character.levels`, in the order they were taken. The first one decides the saving throws,
 * most proficiencies, and gives the most hit points. What was picked stays stored, so a level that goes and comes back brings its picks.
 */

export const MAX_LEVEL = 20;

/** Take another level of a class. */
export const levelUp = ({levels}, ref) => { if (levels.length < MAX_LEVEL) levels.push({class: ref}); };
export const levelDown = ({levels}) => levels.pop();

/** Give a class so many levels, for as far as there is room: the last ones go first. */
export function setClassLevel (character, ref, level) {
	const now = character.levels.filter(it => it.class === ref).length;
	for (let i = now; i < level; i++) levelUp(character, ref);
	for (let i = now; i > level; i--) character.levels.splice(character.levels.findLastIndex(it => it.class === ref), 1);
}

/** Put another class in the place of one. What the hit dice gave is of the old one. */
export function changeClass ({levels}, from, to) {
	for (const [i, row] of levels.entries()) if (row.class === from) levels[i] = {class: to};
}

/** The rows with a hit die to roll: all but the first level, which gives the most. [{row, index}] */
export const rolledLevels = ({levels}) => levels.map((row, index) => ({row, index})).slice(1);

/** Whether a character with an Aspiration can take a class at level 1. One that doesn't name any can become everything. */
export const canBecome = (aspiration, ref) => !aspiration?.levelsUpTo?.length || aspiration.levelsUpTo.some(it => it.toLowerCase() === ref.toLowerCase());
export const describeLevelsUpTo = ({ent, levelsUpTo}) => `${ent.name} levels up to ${levelsUpTo.map(it => it.split("|")[0]).join(", ")}.`;

/* ----- What a level brings ----- */

/** The numbers of a sheet that levels change, by their name. */
function numbersOf (sheet) {
	const out = new Map([["Hit points", sheet.hp.value], ["Proficiency", `+${sheet.prof}`], ["Armor class", sheet.ac.value], ["Speed", sheet.speeds.walk.value]]);
	for (const [id, name] of ABILITIES) out.set(name, sheet.abilities[id].score);
	const {sources, slots, pact, points} = sheet.spellcasting;
	for (const {label, dc} of sources) out.set(`${label} spell save DC`, dc.value);
	if (!points) slots.forEach((count, i) => { if (count) out.set(`${spellLevelName(i + 1)} slots`, count); });
	if (pact) out.set("Pact slots", `${pact.count} of ${spellLevelName(pact.level)}`);
	for (const {name, max} of sheet.resources) out.set(name, max === Infinity ? "Unlimited" : max);
	for (const {name, dice} of sheet.features) if (dice?.dice) out.set(name, dice.dice);
	const attacks = Math.max(1, ...sheet.attacks.map(it => it.times ?? 1));
	if (attacks > 1) out.set("Attacks with one action", attacks);
	return out;
}

const isOfClass = it => !["race", "background", "aspiration", "own"].includes(it.kind);

/**
 * What is different after leveling up, from the sheets before and after it:
 *   numbers   [{name, from, to}], without `from` for what is new
 *   features  the features that are new
 *   choices   what is new to choose or can be chosen more of, and what is still open for the classes
 */
export function compareSheets (before, after) {
	const [was, is] = [numbersOf(before), numbersOf(after)];
	const numbers = [...is].filter(([name, value]) => was.get(name) !== value).map(([name, to]) => ({name, from: was.get(name) ?? null, to}));
	const known = new Set(before.features.map(it => `${it.id}/${it.name}`));
	const asked = new Map(before.choices.map(it => [it.id, it]));
	const highest = sheet => new Map(sheet.spellcasting.sources.map(it => [it.label, it.highest]));
	const [couldCast, canCast] = [highest(before), highest(after)];
	return {
		numbers,
		features: after.features.filter(it => isOfClass(it) && !it.isPlain && !known.has(`${it.id}/${it.name}`)),
		choices: after.choices.filter(it => {
			const old = asked.get(it.id);
			return !old || (it.missing && ["class", "spells"].includes(it.step)) || it.count > old.count || (it.kind === "spell" && it.step === "spells" && (couldCast.get(it.from) ?? 0) < (canCast.get(it.from) ?? 0));
		}),
	};
}

/** The classes that can take the next level: [{ref, level}] with the level it would get to. */
export const nextLevels = character => classesOf(character).filter(it => it.ref).map(({ref, level}) => ({ref, level: level + 1}));
