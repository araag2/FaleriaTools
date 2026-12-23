/** Short ways to write the rules of the classes. What they mean is explained in ../feature-rules.js. */

export const uses = (max, per, more = {}) => ({uses: {max, per, ...more}});
/** A number of uses that is an ability modifier, but at least one, or the proficiency bonus. */
export const usesOf = (ability, per = "long") => uses(ability === "prof" ? ability : `max(1, ${ability})`, per);
/** Once per long rest, and more often for a spell slot of a level or higher, or for points: once(3), once("Sorcery Point", 5) */
export const once = (cost = null, amount = 1) => ({...uses(1, "long"), ...cost && {again: typeof cost === "number" ? {slot: cost} : {name: cost, amount}}});
export const perRest = uses(1, "short");

/** Dice that go with a feature: roll(2, 8, "wis", {is: "healing"}) is 2d8 + Wisdom. */
export const roll = (count, die, plus = 0, more = {}) => ({roll: {count, die, plus, ...more}});
/** A number without dice: flat("class + cha", "temporary") */
export const flat = (value, is = null, type = null) => roll(0, 0, value, {is, type});
/** Dice on top of a hit, once per turn or so. */
export const onHit = (count, die, type = null, more = {}) => roll(count, die, 0, {is: "extra", type, ...more});
export const WEAPON = "type=melee weapon;ranged weapon";
export const onWeaponHit = (count, die, type = null, more = {}) => onHit(count, die, type, {filter: WEAPON, ...more});
/** The die of the points that it spends, such as a superiority die. */
export const spentDie = (more = {}) => ({roll: {die: "pool", ...more}});
/** The psionic energy dice of Soulknives and Psi Warriors: they get larger at levels 5, 11 and 17. */
const psionic = die => uses("2 * prof", "long", {die: `1d${die}`});
export const psionicPower = {...psionic(6), pool: ["Psionic Energy Die"], activation: "passive", atLevel: {5: psionic(8), 11: psionic(10), 17: psionic(12)}};

export const bonus = (to, value, more = {}) => [to].flat().map(it => ({to: it, value, ...more}));
export const advantage = (to, more = {}) => [to].flat().map(it => ({to: it, mode: "advantage", ...more}));
/** Flying and the like, always or while the feature is on. Without a number, it is the walking speed. */
export const moving = (kind, value = "speed", more = {}) => bonus([kind].flat().map(it => `speed.${it}`), value, more);
export const whileOn = {when: "on"};

export const DAMAGE = ["acid", "bludgeoning", "cold", "fire", "force", "lightning", "necrotic", "piercing", "poison", "psychic", "radiant", "slashing", "thunder"];
export const PHYSICAL = ["bludgeoning", "piercing", "slashing"];
export const NONMAGICAL = ["bludgeoning, piercing and slashing from nonmagical attacks"];
export const allBut = (...types) => DAMAGE.filter(it => !types.includes(it));
export const resistOneOf = from => ({resist: [{choose: {from}}]});

export const heavyArmor = {armorProficiencies: [{heavy: true}]};
export const martialWeapons = {weaponProficiencies: [{martial: true}]};
export const skillOf = (from, count = 1) => ({skillProficiencies: [{choose: {from, count}}]});
export const expertiseIn = (count, from = ["anyProficientSkill"]) => ({expertise: [{choose: {from, count}}]});
export const tools = (...names) => ({toolProficiencies: [Object.fromEntries(names.map(it => [it, true]))]});
export const language = name => ({languageProficiencies: [{[name]: true}]});
/** Spells that can be cast without a slot, each so many times per long rest. */
export const castsFree = (spells, times = 1, how = "daily") => ({additionalSpells: [{innate: {_: {[how]: {[times]: spells}}}}]});

export const ONE_HANDED = "property=!two-handed";
export const extraAttack = (count = 2) => ({bonuses: bonus("attacks", count)});
