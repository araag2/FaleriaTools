import {hasProperty, isArmor, isShield, isWeapon, typeOf} from "../equipment.js";
import {slotsFor} from "../slots.js";

/** The infusions of artificers: which items they are for, and what they add. How they are used is in ../infusions.js. */

const charged = {charges: 4, recharge: "dawn", rechargeAmount: "{@dice 1d4}"};
const enhanced = value => ({bonusWeapon: `+${value}`});
const isFocus = it => ["RD", "WD", "ST"].includes(typeOf(it)) || !!it.staff;
const FOCUS = {name: "Wand", type: "WD"};
const isFor = slot => item => !isWeapon(item) && !isShield(item) && slotsFor(item).includes(slot);

/**
 * As a rule of a feature (see feature-rules.js), `infusion` is
 *   fits     which items it is for, as a function
 *   mundane  such an item, {name, type}, for one that isn't in the inventory yet
 *   gives    what it adds to the item
 *   pick     {key, options}: something to choose, which goes to that part of the item
 * One without `fits` makes something of its own: a copy of the item in `makes`, or a creature.
 */
const infusion = (fits, mundane, gives, more = {}) => ({infusion: {fits, mundane, gives, ...more}, activation: "passive"});

export const infusions = {
	"Arcane Propulsion Armor": infusion(isArmor, null, {reqAttune: true, bonuses: [{to: "speed", value: 5}], attack: {name: "Propulsion Gauntlets", type: "M", dmg1: "1d8", dmgType: "O", property: ["T"], range: "20/60", isProficient: true}}),
	"Armor of Magical Strength": infusion(isArmor, null, {reqAttune: true, charges: 6, recharge: "dawn", rechargeAmount: "{@dice 1d6}"}),
	"Boots of the Winding Path": infusion(isFor("feet"), {name: "Boots"}, {reqAttune: true}),
	"Enhanced Arcane Focus": {...infusion(isFocus, FOCUS, {reqAttune: true, bonusSpellAttack: "+1"}), atLevel: {10: infusion(isFocus, FOCUS, {reqAttune: true, bonusSpellAttack: "+2"})}},
	"Enhanced Defense": {...infusion(it => isArmor(it) || isShield(it), null, {bonusAc: "+1"}), atLevel: {10: infusion(it => isArmor(it) || isShield(it), null, {bonusAc: "+2"})}},
	"Enhanced Weapon": {...infusion(isWeapon, null, enhanced(1)), atLevel: {10: infusion(isWeapon, null, enhanced(2))}},
	"Helm of Awareness": infusion(isFor("head"), {name: "Helmet"}, {reqAttune: true, bonuses: [{to: "initiative", mode: "advantage"}]}),
	"Homunculus Servant": {infusion: {creature: "Homunculus Servant"}, activation: "passive"},
	"Mind Sharpener": infusion(it => isArmor(it) || isFor("clothes")(it), {name: "Robe"}, charged),
	"Radiant Weapon": infusion(isWeapon, null, {reqAttune: true, ...enhanced(1), ...charged}),
	"Repeating Shot": infusion(it => isWeapon(it) && (hasProperty(it, "A") || hasProperty(it, "AF")), null, {reqAttune: true, ...enhanced(1)}),
	"Repulsion Shield": infusion(isShield, null, {reqAttune: true, bonusAc: "+1", ...charged}),
	"Resistant Armor": infusion(isArmor, null, {reqAttune: true}, {pick: {key: "resist", label: "Resistance to", options: ["acid", "cold", "fire", "force", "lightning", "necrotic", "poison", "psychic", "radiant", "thunder"]}}),
	"Returning Weapon": infusion(it => isWeapon(it) && hasProperty(it, "T"), null, enhanced(1)),
	"Spell-Refueling Ring": infusion(isFor("ring1"), {name: "Ring", type: "RG"}, {reqAttune: true, charges: 1, recharge: "dawn"}),
	"Replicate Magic Item": {infusion: {isCopy: true}, activation: "passive"},
};
