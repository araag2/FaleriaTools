import {DAMAGE_TYPES, bonusesOf, hasProperty, isActive, isArmor, isShield, isWeapon, typeOf, weightOf} from "./equipment.js";
import {ABILITY_NAMES, modifier} from "./rules.js";
import {Total, calculate} from "./bonuses.js";
import {placeItems} from "./slots.js";
import {shortDice} from "./dice.js";

/** What a companion or a mount wears and carries, and what that does for it. */

/** Useful for a mount, but the books only say it in words. */
const KNOWN = {"horseshoes of speed": [{to: "speed", value: 30}]};

/** How much of its Dexterity counts in an armor. Barding is like the armor it is made after. */
function dexIn (armor, dex, books) {
	const type = typeOf(isArmor(armor) ? armor : books.get("item", armor.baseItem ?? "") ?? {});
	return {LA: dex, MA: Math.min(dex, armor.dexterityMax ?? 2)}[type] ?? 0;
}

/** {slots: {slot: [items]}, ac, speed, save, attacks, load: {weight, max}}, with `ac` and `speed` as totals and `save` what is added to every saving throw. */
export function readGear (creature, items, books) {
	const mods = Object.fromEntries(Object.entries(creature.abilities).map(([id, score]) => [id, modifier(score)]));
	const prof = creature.prof ?? 2;
	const slots = placeItems(items, creature);
	const inSlots = (...names) => names.flatMap(it => slots[it] ?? []).filter(isActive);
	const lookup = name => mods[name] ?? (name === "prof" ? prof : undefined);
	const add = (total, target) => {
		const all = items.filter(isActive).flatMap(it => [...bonusesOf(it), ...KNOWN[it.name.toLowerCase()] ?? []].filter(bonus => bonus.to === target).map(bonus => ({...bonus, from: it.name})));
		for (const {from, value} of all) {
			if (value === undefined) continue;
			try { total.add(from, calculate(value, lookup)); } catch { /* A formula with a typing error counts as nothing */ }
		}
		for (const {from, times} of all) if (times !== undefined) total.add(from, Math.floor(total.value * times) - total.value);
		return total;
	};

	const [armor] = inSlots("body", "barding").filter(it => it.ac);
	const worn = armor && new Total([armor.name, Number(armor.ac)], [ABILITY_NAMES.dex, dexIn(armor, mods.dex, books)]);
	const ac = worn?.value > creature.ac ? worn : new Total([creature.name, creature.ac]);
	for (const it of inSlots("main", "off").filter(isShield)) ac.add(it.name, Number(it.ac ?? 2));

	const speed = new Total([creature.name, Number.parseInt(creature.speed) || 0]);
	if (Number(armor?.strength) > creature.abilities.str) speed.add(`${armor.name} is too heavy`, -10);

	return {
		slots,
		ac: add(ac, "ac"),
		speed: add(speed, "speed"),
		save: add(new Total(), "save").value,
		attacks: inSlots("main", "off").filter(isWeapon).map(it => {
			const mod = typeOf(it) === "R" ? mods.dex : hasProperty(it, "F") ? Math.max(mods.str, mods.dex) : mods.str;
			const magic = key => Number(it[key] ?? it.bonusWeapon ?? 0);
			return {id: it.id, name: it.name, unit: "action", entries: it.entries ?? [], hit: mod + prof + magic("bonusWeaponAttack"), damage: [{dice: shortDice(`${it.dmg1} + ${mod + magic("bonusWeaponDamage")}`), type: DAMAGE_TYPES[it.dmgType] ?? null}]};
		}),
		load: {weight: weightOf(items), max: 15 * creature.abilities.str * (creature.bulk ?? 1)},
	};
}
