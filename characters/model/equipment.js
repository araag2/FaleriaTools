import {refOf} from "./character.js";
import {TOOLS, sentence} from "./rules.js";
import {damageTypesOf} from "./item-kinds.js";

/**
 * Items. A character has copies of them, so that players can change anything: {id, ref, count, isWorn, isAttuned, ...the item as in the books}.
 * `ref` is what it was copied from, or null for the player's own. `wearer` is the id of the creature that has it, if it isn't the character.
 */

/** What an item needs in play. The rest is about the books and the website. */
const KEPT = ["name", "source", "type", "rarity", "weight", "value", "weaponCategory", "property", "range", "reload", "dmg1", "dmg2", "dmgType", "ac", "strength", "stealth", "dexterityMax", "reqAttune", "reqAttuneTags",
	"bonusWeapon", "bonusWeaponAttack", "bonusWeaponDamage", "bonusAc", "bonusSavingThrow", "bonusSpellAttack", "bonusSpellSaveDc", "bonusAbilityCheck", "bonusProficiencyBonus", "ability", "charges", "recharge", "rechargeAmount", "attachedSpells", "resist", "immune", "conditionImmune", "modifySpeed", "mastery", "baseItem", "wondrous", "staff", "poison", "curse", "ammoType", "entries"];
/** What the Faleria Editor stores with an item, see `getOwnRules`. */
const KEPT_RULES = ["bonuses", "uses", "damageTypes", "armorCategory", "toolCategory"];

export function copyItem (ent, {count = 1, name} = {}) {
	const out = {id: crypto.randomUUID(), ref: refOf(ent), count, isWorn: false, isAttuned: false};
	for (const key of KEPT) if (ent[key] !== undefined) out[key] = ent[key];
	if (ent._fullEntries?.length) out.entries = ent._fullEntries.filter(it => it.data?.item__mergedEntryTag !== "property");
	const rules = ent.foundryFlags?.faleria ?? {};
	for (const key of KEPT_RULES) if (rules[key]) out[key] = rules[key];
	if (name) out.name = name;
	return structuredClone(out);
}

export const typeOf = item => item.type?.split("|")[0] ?? "";
export const isArmor = item => ["LA", "MA", "HA"].includes(typeOf(item));
/** How much of a Dexterity modifier counts in an armor: all of it in light armor, up to 2 in medium armor, and nothing in heavy armor, unless the armor says otherwise. */
export function dexterityLimit ({type, dexterityMax: own}) {
	if (own !== undefined) return own ?? Infinity;
	return {LA: Infinity, MA: 2}[typeOf({type})] ?? 0;
}
export const isShield = item => typeOf(item) === "S";
export const isWeapon = item => ["M", "R"].includes(typeOf(item)) && !!(item.dmg1 || item.weaponCategory);
export const hasProperty = (item, letter) => (item.property ?? []).some(it => (it.uid ?? it).split("|")[0] === letter);
/** A magic item: by its rarity or bonus, or for as long as an infusion or a pact makes it one. */
export const isMagic = item => !!(item.bonusWeapon || item.bonusAc || item.infusedWith || item.marks?.includes("pact") || (item.rarity && !["none", "unknown", "unknown (magic)"].includes(item.rarity)) || item.rarity === "unknown (magic)");
/** Something that does nothing until it is worn or held. */
export const isWearable = item => isArmor(item) || isShield(item) || isWeapon(item) || !!(item.reqAttune || item.bonuses?.length || item.charges || item.bonusAc || item.bonusSavingThrow || item.resist);
/** When the charges of an item come back, in our words (see RESTS). */
export const RECHARGES = {dawn: "day", dusk: "day", midnight: "day", restLong: "long", restShort: "short"};
export const weightOf = items => Math.round(items.reduce((sum, it) => sum + (Number(it.weight) || 0) * it.count, 0) * 100) / 100;
/** How many items a character can be attuned to at once. */
export const MAX_ATTUNED = 3;
/** Whether an item does what it does: it is worn or held, and attuned to if it has to be. */
export const isActive = item => item.isWorn && (!item.reqAttune || item.isAttuned);

export const COINS = [["pp", 1000], ["gp", 100], ["ep", 50], ["sp", 10], ["cp", 1]];
/** An amount in copper as coins, with as few as possible: {gp: 9, sp: 5}. */
export function toCoins (copper) {
	const out = {};
	for (const [id, worth] of [["gp", 100], ["sp", 10], ["cp", 1]]) {
		if (copper >= worth) out[id] = Math.floor(copper / worth);
		copper %= worth;
	}
	return out;
}

/** What the bonuses of a magic item go to, in the way of bonuses.js. */
const BONUSES = {bonusAc: "ac", bonusSavingThrow: "save", bonusSpellAttack: "spell.attack", bonusSpellSaveDc: "spell.dc", bonusAbilityCheck: "skill"};
export const bonusesOf = item => [...Object.entries(BONUSES).filter(([key]) => item[key]).map(([key, to]) => ({to, value: Number(item[key])})), ...item.bonuses ?? []];

/** From here on, the items are the character's own, instead of following from what was picked. */
export function ownItems (character, sheet) {
	if (character.items) return;
	character.items = structuredClone(sheet.rawItems);
	character.coins = {...sheet.coins};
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

/* ----- What a new character starts with ----- */

const isFocus = scfType => it => it.scfType === scfType && !it._isItemGroup;
const inTools = key => it => TOOLS[key].includes(it.name.toLowerCase());
/** The books' names for "a weapon of your choice" and the like. */
const CATEGORIES = {
	weapon: ["weapon", it => it._isKind && it.weaponCategory],
	weaponSimple: ["simple weapon", it => it._isKind && it.weaponCategory === "simple"],
	weaponMartial: ["martial weapon", it => it._isKind && it.weaponCategory === "martial"],
	weaponSimpleMelee: ["simple melee weapon", it => it._isKind && it.weaponCategory === "simple" && typeOf(it) === "M"],
	weaponMartialMelee: ["martial melee weapon", it => it._isKind && it.weaponCategory === "martial" && typeOf(it) === "M"],
	instrumentMusical: ["musical instrument", inTools("anyMusicalInstrument")],
	toolArtisan: ["artisan's tools", inTools("anyArtisansTool")],
	setGaming: ["gaming set", inTools("anyGamingSet")],
	focusSpellcastingArcane: ["arcane focus", isFocus("arcane")],
	focusSpellcastingDruidic: ["druidic focus", isFocus("druid")],
	focusSpellcastingHoly: ["holy symbol", isFocus("holy")],
};
const categoriesOf = it => it.equipmentTypes ?? (it.equipmentType ? [it.equipmentType] : null);

const nameOfRef = ref => ref.split("|")[0];
function describe (list) {
	return list.map(it => {
		if (typeof it === "string") return nameOfRef(it);
		if (it.value) return Object.entries(toCoins(it.value)).map(([coin, count]) => `${count} ${coin}`).join(" ");
		const name = it.displayName ?? it.special ?? (it.item ? nameOfRef(it.item) : categoriesOf(it).map(type => `any ${CATEGORIES[type]?.[0] ?? type}`).join(" or "));
		return it.quantity > 1 ? `${it.quantity} × ${name}` : name;
	}).map((it, i) => i ? it : sentence(it)).join(", ");
}

/**
 * Asks for the starting equipment of the Aspiration, class and background, and gives what was picked: {items, coins}.
 * `reader` is a Reader. The items appear once those of the books are loaded.
 */
export function readStartingEquipment (reader) {
	const {books} = reader;
	const items = [];
	let copper = 0;

	// The list is made again after each change, so an item is known by its place in it
	const push = item => {
		const same = item.ref && !isWearable(item) && items.find(it => it.ref === item.ref && it.name === item.name);
		if (same) same.count += item.count;
		else items.push({...item, id: `start/${items.length}`});
	};
	const add = (ref, count = 1, name = undefined) => {
		const ent = books.get("item", ref);
		if (ent?.packContents) return ent.packContents.forEach(it => typeof it === "string" ? add(it, count) : it.special ? addOther(it, count) : add(it.item, (it.quantity ?? 1) * count));
		push(ent ? copyItem(ent, {count, name}) : {ref: null, name: name ?? sentence(nameOfRef(ref)), count, entries: []});
	};
	const addOther = ({special, quantity = 1}, count = 1) => push({ref: null, name: sentence(special), count: quantity * count, entries: []});

	const read = (rows, source, step) => rows.forEach((row, i) => {
		const keys = Object.keys(row);
		let list = row._;
		if (!list) {
			const [picked] = reader.choose({id: `${source.id}/equipment/${i}`, step: "equipment", from: source.label, label: "Equipment", kind: "equipment", options: () => keys.map(key => ({value: key, label: describe(row[key])}))});
			list = row[picked] ?? [];
		}
		list.forEach((it, j) => {
			const categories = categoriesOf(it);
			if (typeof it === "string") add(it);
			else if (it.value) copper += it.value;
			else if (it.special) addOther(it);
			else if (it.item) add(it.item, it.quantity, it.displayName && sentence(it.displayName));
			else if (categories) {
				const isLike = categories.map(type => CATEGORIES[type]?.[1]).filter(Boolean);
				reader.choose({
					id: `${source.id}/equipment/${i}/${j}`,
					step: "equipment",
					from: source.label,
					label: sentence(categories.map(type => CATEGORIES[type]?.[0] ?? type).join(" or ")),
					kind: "item",
					count: it.quantity ?? 1,
					options: () => books.list("item").filter(ent => isLike.some(test => test(ent))).map(ent => ({value: refOf(ent), label: ent.name, ent})),
				}).forEach(ref => add(ref));
			}
			if (it.containsValue) copper += it.containsValue;
		});
	});

	if (reader.aspiration?.startingEquipment) read(reader.aspiration.startingEquipment, {id: "aspiration", label: reader.aspiration.ent.name});
	const first = reader.classes[0];
	if (first?.ent.startingEquipment) {
		const {defaultData, goldAlternative} = first.ent.startingEquipment;
		const source = {id: first.id, label: first.ent.name};
		const gold = /\{@dice (\d+)d(\d+)(?: × (\d+))?/.exec(goldAlternative ?? "");
		let isGold = false;
		if (gold) {
			const average = Math.floor(gold[1] * (Number(gold[2]) + 1) / 2) * (gold[3] ?? 1);
			isGold = reader.choose({
				id: `${source.id}/equipment`,
				step: "equipment",
				from: source.label,
				label: "Start with",
				kind: "equipment",
				options: () => [{value: "items", label: "Equipment"}, {value: "gold", label: `${average} gp to buy it`}],
			})[0] === "gold";
			if (isGold) copper += average * 100;
		}
		if (!isGold) read(defaultData ?? [], source);
	}
	if (reader.background?.startingEquipment) read(reader.background.startingEquipment, {id: "background", label: reader.background.name});

	wearFirst(items);
	return {items, coins: toCoins(copper)};
}

/** Put on the best armor, take the shield, and hold the weapons. */
function wearFirst (items) {
	const armors = items.filter(isArmor).sort((a, b) => b.ac - a.ac);
	for (const it of [armors[0], items.find(isShield), ...items.filter(isWeapon)]) if (it) it.isWorn = true;
}

/* ----- Attacks ----- */

export const DAMAGE_TYPES = {A: "acid", B: "bludgeoning", C: "cold", F: "fire", O: "force", L: "lightning", N: "necrotic", P: "piercing", I: "poison", Y: "psychic", R: "radiant", S: "slashing", T: "thunder"};

/** The kind of weapon that a magic one is: "Flame Tongue Longsword" is a longsword. */
export const kindOf = (weapon, books) => (weapon.baseItem?.split("|")[0] ?? books.get("item", weapon.ref)?._baseName ?? weapon.name).toLowerCase().replace(/^\+\d+ /, "");

/** Whether the proficiencies include a weapon, by its category, its name, or its properties ("Martial weapons that are light"). */
export function isProficientWith (weapon, grants, books) {
	const name = kindOf(weapon, books);
	return grants.some(it => it.kind === "weapon" && (it.filter
		? matchesWeapon(weapon, it.filter)
		: [weapon.weaponCategory, name, weapon.name.toLowerCase()].includes(it.name)));
}

const PROPERTY_LETTERS = {finesse: "F", heavy: "H", light: "L", reach: "R", special: "S", thrown: "T", versatile: "V", "two-handed": "2H"};
/**
 * Whether a weapon matches a filter of the books: "type=martial weapon|property=light;finesse" is a martial weapon that is light or has finesse.
 * With several filters, one of them is enough. "!" stands for "not". Our own rules also use
 *   mark=hex             a weapon that was picked for a feature (see marks.js)
 *   miscellaneous=magic  a magic weapon; "bonus" is one that adds something to attacks
 *   name=longbow
 */
export function matchesWeapon (weapon, filter) {
	if (Array.isArray(filter)) return filter.some(it => matchesWeapon(weapon, it));
	return filter.split("|").every(part => {
		const [key, list = ""] = part.split("=");
		const is = it => {
			switch (key) {
				case "type": return it === `${weapon.weaponCategory} weapon` || it === `${typeOf(weapon) === "R" ? "ranged" : "melee"} weapon`;
				case "property": return hasProperty(weapon, PROPERTY_LETTERS[it]);
				case "damage type": return damageTypesOf(weapon).some(type => it === DAMAGE_TYPES[type]);
				case "mark": return !!weapon.marks?.includes(it);
				case "miscellaneous": return it === "magic" ? isMagic(weapon) : it === "bonus" ? !!weapon.bonusWeapon : true;
				case "name": return it === (weapon.baseItem?.split("|")[0] ?? weapon.name).toLowerCase();
				default: return true;
			}
		};
		return list.toLowerCase().split(";").map(it => it.trim()).some(it => it.startsWith("!") ? !is(it.slice(1)) : is(it));
	});
}
