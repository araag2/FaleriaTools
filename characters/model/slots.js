import {hasProperty, isArmor, isShield, isWeapon, typeOf} from "./equipment.js";
import {ownItems} from "./play.js";

/** Where equipment is worn. An item that is worn has `isWorn`, and the place in `slot`; without one, it goes where it fits. */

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
/** Kinds of places, for an item whose name says nothing or something else. */
export const PLACES = [...NAMES.map(([id]) => [id, SLOTS[id] ?? "Ring"]), ["body", "Armor"], ["hand", "In a hand"], ["other", "Other"]];

const HANDS = ["main", "off", "ready"];
export const isTwoHanded = item => isWeapon(item) && hasProperty(item, "2H");

/** The slots an item fits in, the usual one first. None at all means that nobody knows: the player decides. */
export function slotsFor (item) {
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

/** Whether an item can go in a slot. "Other" takes everything but armor, shields and weapons. */
export function canGoIn (item, slot) {
	const fits = slotsFor(item);
	if (slot === "other") return !isArmor(item) && !isShield(item) && !isWeapon(item);
	return !fits.length || fits.includes(slot);
}

/** The slot an item goes to by itself: a free one if there is, given what is where: {slot: [items]}. */
function findSlot (item, placed) {
	const isFree = slot => isRoomy(slot) || !placed[slot]?.length;
	const twoHanded = placed.main?.some(isTwoHanded);
	if (!isWeapon(item)) return slotsFor(item).find(it => isFree(it) && !(it === "off" && twoHanded)) ?? slotsFor(item)[0] ?? "other";
	if (isFree("main") && !(isTwoHanded(item) && !isFree("off"))) return "main";
	// A second weapon is only of use if both are light
	const isPair = hasProperty(item, "L") && placed.main?.some(it => hasProperty(it, "L"));
	return isPair && isFree("off") ? "off" : "ready";
}

/** What is worn where: {slot: [items]}. Items that don't say it, or that share a place with another, go to the next one that fits. */
export function placeItems (items) {
	const out = {};
	const put = (item, slot) => (out[slot] ??= []).push(item);
	const worn = items.filter(it => it.isWorn);
	const later = [];
	for (const it of worn) {
		if (it.slot in SLOTS && (isRoomy(it.slot) || !out[it.slot])) put(it, it.slot);
		else later.push(it);
	}
	for (const it of later.sort((a, b) => isWeapon(a) - isWeapon(b))) {
		const slot = findSlot(it, out);
		put(it, isRoomy(slot) || !out[slot] ? slot : isWeapon(it) ? "ready" : "other");
	}
	return out;
}

/** Put an item away, together with others that are exactly the same. */
function putAway (item, items) {
	item.isWorn = false;
	delete item.slot;
	const contentOf = ({id, count, ...rest}) => JSON.stringify(Object.entries(rest).sort(([a], [b]) => a.localeCompare(b)));
	const same = !item.charges && items.find(it => it !== item && !it.isWorn && contentOf(it) === contentOf(item));
	if (!same) return;
	same.count += item.count;
	items.splice(items.indexOf(item), 1);
}

/** Wear or hold an item, in a slot or where it fits. What was there makes room: it takes the place the item came from, or is put away. */
export function equip (character, sheet, id, slot = null) {
	ownItems(character, sheet);
	const {items} = character;
	const placed = placeItems(items);
	for (const [at, list] of Object.entries(placed)) for (const it of list) it.slot = at;
	let item = items.find(it => it.id === id);
	const from = item.isWorn ? item.slot : null;
	slot ??= findSlot(item, placed);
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
		if (from && !isRoomy(from) && canGoIn(it, from) && !(from === "off" && isTwoHanded(it))) it.slot = from;
		else if (isWeapon(it)) it.slot = "ready";
		else putAway(it, items);
	}
	Object.assign(item, {isWorn: true, slot});
}

export function unequip (character, sheet, id) {
	ownItems(character, sheet);
	putAway(character.items.find(it => it.id === id), character.items);
}
