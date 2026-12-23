import {hasProperty, isArmor, isShield, isWeapon, ownItems, typeOf} from "./equipment.js";

/**
 * Where equipment is worn. An item that is worn has `isWorn`, and the place in `slot`; without one, it goes where it fits.
 * A creature of `character.state.summons` can wear things too: such an item has its id in `wearer`. In the functions, `wearer` is that creature, or null for the character.
 */

export const SLOTS = {
	head: "Head",
	eyes: "Eyes",
	neck: "Neck",
	back: "Cloak",
	body: "Armor",
	clothes: "Clothes",
	wrists: "Bracers",
	hands: "Gloves",
	waist: "Belt",
	feet: "Boots",
	ring1: "Ring",
	ring2: "Ring",
	main: "Main hand",
	off: "Off hand",
	ready: "At the ready",
	other: "Other",
};
const COMPANION_SLOTS = {body: "Armor", main: "Main hand", off: "Off hand", other: "Other"};
const MOUNT_SLOTS = {barding: "Barding", harness: "Harness", saddle: "Saddle", other: "Other"};
export const slotsOf = wearer => !wearer ? SLOTS : wearer.isMount ? MOUNT_SLOTS : COMPANION_SLOTS;
/** These hold any number of items: further weapons to fight with, and what has no place of its own. */
const isRoomy = slot => slot === "ready" || slot === "other";

/** The books don't say where a wondrous item is worn, but its name does. */
const NAMES = [
	["head", /\b(helm|helmet|hat|cap|crown|circlet|headband|diadem|tiara|mask|hood|turban|coronet)\b/i],
	["eyes", /\b(goggles|eyes of|lenses|spectacles|glasses|monocle|eyepatch)\b/i],
	["neck", /\b(amulet|necklace|periapt|medallion|pendant|talisman|scarab|brooch|locket|torc|choker)\b/i],
	["back", /\b(cloak|cape|mantle|wings of flying)\b/i],
	["wrists", /\b(bracers?|bracelets?|armbands?|vambraces?)\b/i],
	["hands", /\b(gloves?|gauntlets?|mittens?|wraps of)\b/i],
	["waist", /\b(belt|girdle|sash)\b/i],
	["feet", /\b(boots?|slippers|shoes|sandals|greaves)\b/i],
	["clothes", /\b(robes?|clothes|vestments?|vest|shirt|tunic|costume)\b/i],
	["ring", /\bring\b/i],
];
const TACK = [
	["barding", /\bbarding\b/i],
	["harness", /\b(harness|bridle|halter|yoke)\b|^reins\b/i],
	["saddle", /\bsaddle\b/i],
];
/** Kinds of places, for an item whose name says nothing or something else. */
export const PLACES = [...NAMES.map(([id]) => [id, SLOTS[id] ?? "Ring"]), ["body", "Armor"], ["hand", "In a hand"], ["other", "Other"], ...TACK.map(([id]) => [id, `${MOUNT_SLOTS[id]} (mount)`])];

/** The place on a mount that an item is made for, or null. */
export const tackPlaceOf = item => TACK.find(([id, sign]) => item.place ? item.place === id : sign.test(item.name))?.[0] ?? null;

const HANDS = ["main", "off", "ready"];
export const isTwoHanded = item => isWeapon(item) && hasProperty(item, "2H");

/** The slots an item fits in, the usual one first. None at all means that nobody knows: the player decides. */
export function slotsFor (item, wearer = null) {
	const tack = tackPlaceOf(item);
	if (wearer?.isMount) return tack ? [tack] : isArmor(item) ? ["barding"] : [];
	if (tack) return [];
	// Few things are made for other creatures, so what isn't armor or for a hand is somewhere else on them
	if (wearer) return slotsFor(item).filter(it => it in COMPANION_SLOTS && it !== "other");
	if (item.place === "ring") return ["ring1", "ring2"];
	if (item.place === "hand") return HANDS;
	if (item.place) return [item.place];
	if (isArmor(item)) return ["body"];
	if (isShield(item)) return ["off"];
	if (isWeapon(item)) return isTwoHanded(item) ? ["main", "ready"] : HANDS;
	if (typeOf(item) === "RG") return ["ring1", "ring2"];
	if (["WD", "RD", "ST"].includes(typeOf(item)) || item.staff) return ["off", "main", "ready"];
	if (["P", "SC", "$"].includes(typeOf(item))) return [];
	const [place] = NAMES.find(([, sign]) => sign.test(item.name)) ?? [];
	return place === "ring" ? ["ring1", "ring2"] : place ? [place] : [];
}

/** Whether an item can go in a slot. "Other" takes everything but armor, shields and weapons, which creatures can carry there. */
export function canGoIn (item, slot, wearer = null) {
	const fits = slotsFor(item, wearer);
	if (wearer) return slot === "other" || (fits.length ? fits.includes(slot) : !tackPlaceOf(item) && !slotsFor(item).length);
	if (tackPlaceOf(item)) return false;
	if (slot === "other") return !isArmor(item) && !isShield(item) && !isWeapon(item);
	return !fits.length || fits.includes(slot);
}

/** The slot an item goes to by itself: a free one if there is, given what is where: {slot: [items]}. */
function findSlot (item, placed, wearer) {
	const isFree = slot => isRoomy(slot) || !placed[slot]?.length;
	const twoHanded = placed.main?.some(isTwoHanded);
	const fits = slotsFor(item, wearer);
	if (!isWeapon(item) || wearer) return fits.find(it => isFree(it) && !(it === "off" && twoHanded)) ?? fits[0] ?? "other";
	if (isFree("main") && !(isTwoHanded(item) && !isFree("off"))) return "main";
	// A second weapon is only of use if both are light
	const isPair = hasProperty(item, "L") && placed.main?.some(it => hasProperty(it, "L"));
	return isPair && isFree("off") ? "off" : "ready";
}

/** What one of them wears where: {slot: [items]}. Items that don't say it, or that share a place with another, go to the next one that fits. */
export function placeItems (items, wearer = null) {
	const slots = slotsOf(wearer);
	const out = {};
	const put = (item, slot) => (out[slot] ??= []).push(item);
	const worn = items.filter(it => it.isWorn);
	const later = [];
	for (const it of worn) {
		if (it.slot in slots && (isRoomy(it.slot) || !out[it.slot])) put(it, it.slot);
		else later.push(it);
	}
	for (const it of later.sort((a, b) => isWeapon(a) - isWeapon(b))) {
		const slot = findSlot(it, out, wearer);
		put(it, isRoomy(slot) || !out[slot] ? slot : isWeapon(it) && "ready" in slots ? "ready" : "other");
	}
	return out;
}

/** Hand an item to someone else. Nobody is attuned to it then. */
function setWearer (item, wearer) {
	if ((item.wearer ?? null) === (wearer?.id ?? null)) return;
	item.isAttuned = false;
	if (wearer) item.wearer = wearer.id;
	else delete item.wearer;
}

/** Put an item away, in the character's inventory, together with others that are exactly the same. One that a feature or an infusion works with stays on its own. */
function putAway (item, {items, state}) {
	item.isWorn = false;
	delete item.slot;
	setWearer(item, null);
	const contentOf = ({id, count, ...rest}) => JSON.stringify(Object.entries(rest).sort(([a], [b]) => a.localeCompare(b)));
	const isSpecial = ({id}) => Object.values(state.marks).some(it => it.includes(id)) || state.infused.some(it => it.item === id);
	const same = !item.charges && !isSpecial(item) && items.find(it => it !== item && !it.isWorn && !isSpecial(it) && contentOf(it) === contentOf(item));
	if (!same) return;
	same.count += item.count;
	items.splice(items.indexOf(item), 1);
}

/** Wear or hold an item, in a slot or where it fits. What was there makes room: it takes the place the item came from, or is put away. */
export function equip (character, sheet, id, slot = null, wearer = null) {
	ownItems(character, sheet);
	const {items} = character;
	const isTheirs = it => (it.wearer ?? null) === (wearer?.id ?? null);
	const placed = placeItems(items.filter(isTheirs), wearer);
	for (const [at, list] of Object.entries(placed)) for (const it of list) it.slot = at;
	let item = items.find(it => it.id === id);
	const from = item.isWorn && isTheirs(item) ? item.slot : null;
	slot ??= findSlot(item, placed, wearer);
	if (slot === from) return;
	if (item.count > 1 && !isRoomy(slot)) {
		// One of several: the others stay where they are
		item.count--;
		item = {...structuredClone(item), id: crypto.randomUUID(), count: 1};
		items.push(item);
	}
	const inTheWay = [
		...isRoomy(slot) ? [] : placed[slot] ?? [],
		...slot === "main" && isTwoHanded(item) ? placed.off ?? [] : [],
		...slot === "off" ? (placed.main ?? []).filter(isTwoHanded) : [],
	];
	for (const it of inTheWay) {
		if (it === item) continue;
		if (from && !isRoomy(from) && canGoIn(it, from, wearer) && !(from === "off" && isTwoHanded(it))) it.slot = from;
		else if (isWeapon(it) && !wearer) it.slot = "ready";
		else putAway(it, character);
	}
	setWearer(item, wearer);
	Object.assign(item, {isWorn: true, slot});
}

export function unequip (character, sheet, id) {
	ownItems(character, sheet);
	putAway(character.items.find(it => it.id === id), character);
}

/** A creature goes: what it had comes back to the character. */
export function takeAll (character, {id}) {
	for (const it of character.items?.filter(it => it.wearer === id) ?? []) putAway(it, character);
}
