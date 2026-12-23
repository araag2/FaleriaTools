import {clone, isSame} from "../fields.js";
import {mapTexts} from "../../shared/text.js";

/** The "+1", "+2" and "+3" versions of an item. Each is an item of its own, connected to the plain one only by its name. */

const LEVELS = [1, 2, 3];
const BONUS_KEYS = ["bonusWeapon", "bonusAc", "bonusSpellAttack", "bonusSpellSaveDc"];
const RARITIES = ["common", "uncommon", "rare", "very rare", "legendary"];
const typeOf = ent => String(ent.type ?? "").split("|")[0];

/** "+1 Flail" or "Flail +1" -> [1, "Flail"]; without a bonus -> [0, name] */
function splitName (name) {
	const [, before, rest] = /^\+(\d)\s+(.+)$/.exec(name) ?? [];
	if (before) return [Number(before), rest];
	const [, base, after] = /^(.+?)\s+\+(\d)$/.exec(name) ?? [];
	return after ? [Number(after), base] : [0, name];
}

/** The name of another version, in the style of this one's: "Flail +1" -> "Flail +2", otherwise "+2 Flail". */
function getName (name, num) {
	const [bonus, base] = splitName(name);
	return bonus && !name.startsWith("+") ? `${base} +${num}` : `+${num} ${base}`;
}

const bonusIn = (ent, key) => Number(/^\+(\d)$/.exec(ent[key] ?? "")?.[1] ?? 0);

/** Where the bonus goes: attacks and damage for weapons, AC for armor, and spell attacks and save DC for anything else. */
function getBonusKeys (ent) {
	const type = typeOf(ent);
	if (["LA", "MA", "HA", "S"].includes(type)) return ["bonusAc"];
	if (["M", "R", "A", "AF"].includes(type) || ent.weaponCategory || ent.dmg1) return ["bonusWeapon"];
	const present = BONUS_KEYS.filter(k => bonusIn(ent, k));
	return present.length ? present : ["bonusSpellAttack", "bonusSpellSaveDc"];
}

/** The bonus an item already has, from its name or its fields. */
const getBonus = ent => Math.max(splitName(ent.name)[0], ...getBonusKeys(ent).map(k => bonusIn(ent, k)));

function getSentence (ent, keys, num) {
	const type = typeOf(ent);
	if (isSame(keys, ["bonusWeapon"])) return `You have a +${num} bonus to attack and damage rolls made with this ${["A", "AF"].includes(type) ? "piece of magic ammunition" : "magic weapon"}.`;
	if (isSame(keys, ["bonusAc"])) return `You have a +${num} bonus to AC while ${type === "S" ? "holding this shield" : "wearing this armor"}.`;
	if (isSame(keys, ["bonusSpellAttack", "bonusSpellSaveDc"])) return `While holding or wearing this item, you have a +${num} bonus to spell attack rolls and spell save DC.`;
	return null;
}

/** The +num version of an item: its name, bonus, rarity (a step up for each +1) and the sentence that says so. Without a price. */
export function makeVersion (ent, num) {
	const [bonus, keys] = [getBonus(ent), getBonusKeys(ent)];
	const {value, ...out} = clone(ent);
	out.name = getName(ent.name, num);
	for (const k of [...keys, ...BONUS_KEYS.filter(k => bonus && bonusIn(ent, k) === bonus)]) out[k] = `+${num}`;
	const rarity = RARITIES.indexOf(!ent.rarity || ent.rarity === "none" ? "common" : ent.rarity); // a mundane flail counts as common
	if (rarity >= 0) out.rarity = RARITIES[Math.min(rarity + num - bonus, RARITIES.length - 1)];

	// Raise a "+1 bonus to attack rolls" that is already in the text, instead of adding a second sentence
	const inText = new RegExp(`\\+${bonus}(?= bonus to (?:the )?(?:attack|damage|weapon attack|spell attack|spell save|AC\\b|armor class|\\{@variantrule armor class))`, "gi");
	let isRaised = false;
	const entries = mapTexts(out.entries ?? [], txt => bonus ? txt.replace(inText, () => { isRaised = true; return `+${num}`; }) : txt);
	const sentence = isRaised ? null : getSentence(ent, keys, num);
	out.entries = sentence ? [sentence, ...entries] : entries;
	return out;
}

/** The position in the book of the other versions of an item: {1: 4, 2: 5}. */
function findVersions (book, ent) {
	const [, base] = splitName(ent.name);
	const out = {};
	for (const num of LEVELS) {
		for (const name of [`+${num} ${base}`, `${base} +${num}`]) {
			const at = book.find("item", {name});
			if (at >= 0 && name.toLowerCase() !== ent.name.toLowerCase()) out[num] ??= at;
		}
	}
	return out;
}

/** [{num, name, index}] of the versions an item can have. `index` is -1 for one that the book doesn't have yet. */
export function getVersions (book, ent) {
	const found = findVersions(book, ent);
	return LEVELS.filter(num => num > getBonus(ent)).map(num => ({num, name: getName(ent.name, num), index: found[num] ?? -1}));
}

/** [{index, ent}] of the versions that have to change to keep up with a change from `before` to `after`. */
export function getOutdated (book, before, after) {
	const found = findVersions(book, before);
	const [bonus, base] = splitName(before.name);
	const isLowest = !bonus || (book.find("item", {name: base}) < 0 && !Object.keys(found).some(num => num < bonus));
	if (!isLowest) return [];
	return Object.entries(found)
		.filter(([num]) => num > getBonus(before) && num > getBonus(after))
		.map(([num, index]) => ({num, index, ent: makeVersion(after, Number(num))}))
		.filter(({num, index, ent}) => !isSame(ent, makeVersion(before, Number(num))) && !isSame(ent, book.data.item[index]) && book.find("item", ent, index) < 0)
		.map(({index, ent}) => ({index, ent}));
}
