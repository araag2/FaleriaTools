import {artificer} from "./classes/artificer.js";
import {barbarian} from "./classes/barbarian.js";
import {bard} from "./classes/bard.js";
import {cleric} from "./classes/cleric.js";
import {druid} from "./classes/druid.js";
import {feats, fightingStyles, styleOptions} from "./feats.js";
import {fighter} from "./classes/fighter.js";
import {infusions} from "./classes/infusions.js";
import {monk} from "./classes/monk.js";
import {paladin} from "./classes/paladin.js";
import {ranger} from "./classes/ranger.js";
import {rogue} from "./classes/rogue.js";
import {sorcerer} from "./classes/sorcerer.js";
import {warlock} from "./classes/warlock.js";
import {wizard} from "./classes/wizard.js";

/**
 * What features do to a character, where the books only say it in words. Each class has a file in classes/, and the feats are in feats.js.
 * Proficiencies, expertise, resistances, senses and spells are written as in the books ("skillProficiencies", "expertise", "darkvision").
 *
 * Numbers (see bonuses.js for bonuses, uses and formulas)
 *   bonuses    besides those of TARGETS: "attacks" (how many with one action), "attunement", "critical.from" (19), "critical.melee" (more dice), "concentration",
 *              "ac.medium" (how much Dexterity counts in medium armor), "check.other" and "check.other.str" (checks without proficiency), and "spell.damage" and
 *              "spell.healing" with a filter for spells ("level=0", "name=eldritch blast", "damage type=fire;cold"); `perLevel` is for each level of the spell
 *   when       a condition of build.js, such as "armor", "raging", "concentrating", "form", "with wildfire spirit" (a creature that is there) or
 *              "holding name=spear" (a weapon in hand), or several that all have to be true
 *   uses       how often it can be used
 *   again      {slot: 2} or {name, amount}: when no uses are left, a spell slot of that level or higher, or points, are spent instead
 *   atInitiative  so many uses are there at least when combat begins
 *   asks       the player says how much to spend at once: "healing" for hit points, such as Lay on Hands, or "dice" for dice that heal (`uses.most` at once)
 *   roll       {count, die, plus, is, type}: dice that go with it, or only a number without a die. `die: "pool"` is the die of the points that it spends, which is
 *              also what a feature without a `roll` gets. With `isPerCost`, there are as many as points or levels of the slot are spent. `is` says what for:
 *              "healing" and "temporary" for the character itself, "others" and "shared" for hit points of others, "reduction" for damage that is prevented,
 *              or "extra" on top of a hit with a weapon that fits the `filter`
 *   atLevel    {5: {...}}: what replaces the above from a level of the class on
 *
 * On and off
 *   isSwitch   the feature can be on or off, such as Rage; bonuses with `when: "on"` count while it is on. Its dice are to roll while it is on, but temporary
 *              hit points come when it is turned on
 *   lasts      how long it stays on: until a rest, or "turn" (until the next one), or "always"
 *   group      only one of those with the same group is on; with `swapsFreely`, changing to another costs nothing
 *   whileOn    what else it gives while it is on, such as resistances
 *   whileRaging  the same while the character rages
 *
 * Points that several features spend
 *   pool       ["Focus Point"]: its uses are what others spend, under these names
 *   cost       {name, amount}, or {slot: 1} for a spell slot (only of a warlock with `isPact`): what it spends. With `amountMin` and `amountMax`, the player says
 *              how much. The books mostly say this themselves (`consumes`); null is for nothing
 *   gives      what using it gives back: "action", "slots", "pact", or the name of a pool
 *   recover    {levels, isOne}: spell slots to take back, up to so many levels together
 *   freeCast   the name of a spell that its uses can cast
 *
 * Weapons. A filter is as in equipment.js; a weapon can have a mark, such as "mark=hex"
 *   weapons    {abilities, die, filter, when}: other abilities or damage for weapons
 *   unarmed    {abilities, die, when}: a better unarmed strike
 *   attacks    [{name, type, dmg1, dmgType, property, range, abilities, unit, when}]: attacks that need no item
 *   bonusAttack {with, note, when, filter}: an attack as a bonus action, with a weapon or "unarmed"
 *   marks      {id, label, count, filter, isAutomatic}: the player picks weapons for this feature (see marks.js)
 *   kinds      {mark, picks: [{key, label, count, filter}]}: the player picks kinds of weapons, which all get the mark
 *   isOffHandFull   the ability modifier also counts for the damage of the off hand
 *   masteries  how many kinds of weapons the character has mastered
 *
 * And
 *   parts      names of parts of the text that are features of their own, or {name: rules}; what the books say spends points always is
 *   element    {key: "ancestry", label, from}: a type of damage to pick, which rules of the class can then name: "$ancestry". With `by` it follows from
 *              another pick: {key, by: "spells/which", values: {Dao: "bludgeoning"}}
 *   extendsDarkvision  60 feet of darkvision, or so much more for those who have it
 *   activation how it is used, if the text says it in a way that activation.js can't read
 *   asBonus    names of the usual actions that also go as a bonus action
 *   infuses    how many items can be infused at once; infusesMore adds to it (see infusions.js)
 *   masters    spells of the spellbook that can be cast without a slot
 *   form       {rating, canFly, temporary, hours, ac}: it changes the character into a beast (see shape.js); formMore makes that better
 *   isReliable a 9 or lower on a d20 is a 10 for skills with proficiency, or for a list of skills and "concentration"
 * The entries of the custom books have the same in `foundryFlags.faleria`, which the Faleria Editor writes.
 */

const CLASSES = [artificer, barbarian, bard, cleric, druid, fighter, monk, paladin, ranger, rogue, sorcerer, warlock, wizard];
const join = key => Object.assign({}, ...CLASSES.map(it => it[key]));

export const featureRules = {
	/** By class, then by the name of the feature. */
	class: join("class"),
	/** By "class/subclass", then by the name of the feature. */
	subclass: join("subclass"),
	feat: feats,
	optionalfeature: {
		...styleOptions,
		...Object.fromEntries(Object.entries(infusions).map(([name, rule]) => [`${name}|TCE`, rule])),
		...join("optionalfeature"),
	},
	/** What is picked inside a feature, by "feature/option". */
	option: {
		...Object.fromEntries(Object.entries(fightingStyles).map(([name, rule]) => [`Fighting Style/${name}`, rule])),
		...join("option"),
	},
	/** How a class or subclass casts: {schools, free, counted, points}, see spellcasting.js. */
	casting: join("casting"),
	/** The optional features that a class always has in Faleria. */
	given: join("given"),
};

/** The rules of a feature at a level of its class. */
export function rulesAt (rules, level) {
	if (!rules?.atLevel) return rules;
	const {atLevel, ...out} = rules;
	for (const [from, more] of Object.entries(atLevel)) if (Number(from) <= level) Object.assign(out, more);
	return out;
}
