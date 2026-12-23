import {end} from "./lasting.js";
import {hasProperty, isArmor, isMagic, isShield, isWeapon, ownItems, typeOf} from "./equipment.js";
import {slotsFor} from "./slots.js";

/**
 * The infusions of artificers: an item that has one is a magic item for as long as it does.
 * Those that are at work are in `character.state.infused`, the oldest first: {id, ref, item, name, pick}
 *   ref    the infusion that was used ("Enhanced Weapon|TCE"); each can be in one item at a time
 *   item   the id of the item, or null for one that the character doesn't have, such as a friend's. Its name is in `name`
 *   pick   what was chosen with it, such as a damage type
 * The items themselves stay as they are: build.js adds to them what the infusion gives.
 */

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

/** "Replicate Magic Item|TCE#bag of holding|dmg": the infusion, and the item it makes. */
export const madeBy = ref => ref.split("#")[1] ?? null;

/** Whether an infusion can go in an item: one that isn't magic already. */
export const canInfuse = ({fits}, item) => !!fits && fits(item) && !isMagic(item);

/** An item with what its infusion adds. `known` are the features of the infusions. */
export function withInfusion (item, infused, known) {
	const at = infused.find(it => it.item === item.id);
	const feature = at && known.find(it => it.infusion && it.ref === at.ref);
	if (!feature?.infusion.gives) return at ? {...item, infusedWith: feature?.name ?? at.name} : item;
	const {gives: {bonuses, attack, ...gives}, pick} = feature.infusion;
	return {
		...item,
		...gives,
		...bonuses && {bonuses: [...item.bonuses ?? [], ...bonuses]},
		...pick && at.pick && {[pick.key]: [...item[pick.key] ?? [], at.pick]},
		...attack && {attack},
		infusedWith: feature.name,
		entries: [...item.entries ?? [], {type: "entries", name: feature.name, entries: feature.entries}],
	};
}

/* ----- In play ----- */

/** Take an infusion back. What it made is gone, an item or a creature, and nobody is attuned to the item any more. */
export function endInfusion (character, id) {
	const {state, items} = character;
	const at = state.infused.find(it => it.id === id);
	state.infused = state.infused.filter(it => it !== at);
	if (at && !at.item) for (const {id: made} of state.summons.filter(it => it.name === at.name)) end(character, made);
	if (!at?.item || !items) return;
	if (madeBy(at.ref)) character.items = items.filter(it => it.id !== at.item);
	else {
		const item = items.find(it => it.id === at.item);
		if (item) item.isAttuned = false;
	}
}

/**
 * Use an infusion: on an `item`, on one that is made for it, or with only a `name` on something the character doesn't have.
 * It ends where it was before, and so does the oldest one if there are too many. Gives the names of the items whose infusion ended for that.
 */
export function infuse (character, sheet, {ref, infusion: {gives}}, {item = null, name = null, pick = null, isNew = false}) {
	ownItems(character, sheet);
	const {state} = character;
	const same = state.infused.find(it => it.ref === ref);
	if (same) endInfusion(character, same.id);
	if (isNew) {
		item = {count: 1, isWorn: false, isAttuned: false, ref: null, entries: [], ...item, id: crypto.randomUUID()};
		character.items.push(item);
	} else if (item) item = splitOff(character, item.id);
	const canAttune = sheet.load.attuned < sheet.load.maxAttuned;
	if (item && (gives?.reqAttune || item.reqAttune) && canAttune) item.isAttuned = true;
	state.infused.push({id: crypto.randomUUID(), ref, item: item?.id ?? null, name: item?.name ?? name, pick});
	const over = state.infused.slice(0, Math.max(0, state.infused.length - sheet.infusions.max));
	for (const it of over) endInfusion(character, it.id);
	return over.map(it => it.name);
}

/** One of several of the same, as an item of its own. */
export function splitOff ({items}, id) {
	const item = items.find(it => it.id === id);
	if (!(item.count > 1)) return item;
	item.count--;
	const one = {...structuredClone(item), id: crypto.randomUUID(), count: 1};
	items.splice(items.indexOf(item) + 1, 0, one);
	return one;
}
