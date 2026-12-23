/** Short ways to write the rules of the classes. What they mean is explained in ../feature-rules.js. */

export const uses = (max, per, more = {}) => ({uses: {max, per, ...more}});
/** Dice that go with a feature: roll(2, 8, "wis", {is: "healing"}) is 2d8 + Wisdom. */
export const roll = (count, die, plus = 0, more = {}) => ({roll: {count, die, plus, ...more}});
/** Dice on top of a hit, once per turn or so. */
export const onHit = (count, die, type = null, more = {}) => roll(count, die, 0, {is: "extra", type, ...more});
/** The psionic energy dice of Soulknives and Psi Warriors: they get larger at levels 5, 11 and 17. */
const psionic = die => uses("2 * prof", "long", {die: `1d${die}`});
export const psionicPower = {...psionic(6), pool: ["Psionic Energy Die"], activation: "passive", atLevel: {5: psionic(8), 11: psionic(10), 17: psionic(12)}};
export const bonus = (to, value, more = {}) => [to].flat().map(it => ({to: it, value, ...more}));
export const advantage = (to, more = {}) => [to].flat().map(it => ({to: it, mode: "advantage", ...more}));

export const heavyArmor = {armorProficiencies: [{heavy: true}]};
export const martialWeapons = {weaponProficiencies: [{martial: true}]};
export const skillOf = (from, count = 1) => ({skillProficiencies: [{choose: {from, count}}]});
export const expertiseIn = (count, from = ["anyProficientSkill"]) => ({expertise: [{choose: {from, count}}]});
export const tool = name => ({toolProficiencies: [{[name]: true}]});
export const language = name => ({languageProficiencies: [{[name]: true}]});

export const ONE_HANDED = "property=!two-handed";
export const extraAttack = (count = 2) => ({bonuses: bonus("attacks", count)});
