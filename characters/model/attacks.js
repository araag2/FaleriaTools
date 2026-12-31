import {DAMAGE_TYPES, hasProperty, isProficientWith, isWeapon, kindOf, matchesWeapon, typeOf} from "./equipment.js";
import {ABILITY_NAMES} from "./rules.js";
import {Total} from "./bonuses.js";
import {isTwoHanded} from "./slots.js";
import {damageTypesOf} from "./item-kinds.js";

/**
 * What the character can attack with: the weapons at hand, those that a feature brings, and its fists. An attack:
 *   {id, name, item, kind, unit, isProficient, hit, damage, dice, twoHanded, damageType, otherTypes, mastery, range, times, asBonus, extras, critical}
 * `hit` and `damage` are totals. `otherTypes` are what the player can choose instead of its `damageType`. `times` is how many go with one action, and `asBonus` when it can also be a bonus action, in words.
 * `extras` are the ids of the features whose dice can come on top of a hit. `critical` is {from, dice}: from which number on the d20, and what it adds.
 *
 * `context` has the sheet so far and the functions of build.js:
 *   sum(targets, {isWeapon, item}, ...parts), least and most (targets, item), evaluate(formula, feature), holds(when, id), has(kind, name)
 */

const withSign = value => value ? ` ${value < 0 ? "−" : "+"} ${Math.abs(value)}` : "";
const diceWith = (die, total) => `${die ?? ""}${total.plusDice}${withSign(total.value)}`.trim();
const facesOf = dice => Number(/d(\d+)/.exec(dice)?.[1] ?? 0);
const timesDie = (dice, count) => count && facesOf(dice) ? `${count}d${facesOf(dice)}` : null;

/** What features and spells do for a weapon, or for unarmed strikes: [{abilities, faces}] */
const getSpecial = (key, {special, evaluate, holds}, isLike = () => true) => special
	.filter(it => it[key] && holds(it[key].when, it.id) && isLike(it[key]))
	.map(it => ({abilities: it[key].abilities ?? [], faces: it[key].die ? evaluate(it[key].die, it) : 0}));

/** When it can also be made with a bonus action. */
const asBonus = (item, {features, holds}) => features.find(({id, bonusAttack: it}) => it && holds(it.when, id) && (item ? it.with !== "unarmed" && (!it.filter || matchesWeapon(item, it.filter)) : it.with === "unarmed"))?.bonusAttack.note ?? null;
/** The features whose dice come on top of a hit. */
export const extrasFor = (name, item, {features, holds}) => features.filter(({id, roll}) => roll?.is === "extra" && holds(roll.when, id) && (!roll.with || roll.with === name) && (!roll.filter || (item && matchesWeapon(item, roll.filter)))).map(it => it.id);

const criticalOf = (item, kind, dice, {least, most}) => ({from: least("critical.from", item, 20), dice: timesDie(dice, most(`critical.${kind}`, item, 0))});

export function getAttacks ({main = [], off = [], ready = []}, context) {
	const [first] = main.filter(isWeapon);
	const isPair = !!first && off.some(it => isWeapon(it) && hasProperty(it, "L")) && hasProperty(first, "L");
	const all = [
		...[...main, ...ready].filter(isWeapon).map(it => getAttack(it, context)),
		...off.filter(isWeapon).map(it => getAttack(it, {...context, isOffHand: isPair})),
		...context.brought.map(it => getAttack(it, {...context, isOffHand: it.unit === "bonus", isFull: true})),
	];
	const keyOf = ({name, unit, dice, hit}) => [name, unit, dice, hit.value].join("|");
	return [...all.filter((it, i) => all.findIndex(other => keyOf(other) === keyOf(it)) === i), getUnarmedStrike(context)];
}

/** The ability with the highest modifier. */
const bestOf = ({abilities}, ids) => ids.reduce((best, it) => abilities[it].mod > abilities[best].mod ? it : best);

function getAttack (item, context) {
	const {sheet, sum, books, grants, prof, most, has, features, isOffHand, isFull} = context;
	const isRanged = typeOf(item) === "R";
	const kind = isRanged ? "ranged" : "melee";
	const special = getSpecial("weapons", context, it => !it.filter || matchesWeapon(item, it.filter));
	const abilities = [isRanged ? "dex" : "str", ...(hasProperty(item, "F") ? ["dex"] : []), ...item.abilities ?? [], ...special.flatMap(it => it.abilities)];
	const ability = bestOf(sheet, abilities);
	const isProficient = item.isProficient || isProficientWith(item, grants, books);
	const magic = key => Number(item[key] ?? item.bonusWeapon ?? 0);
	const mod = [ABILITY_NAMES[ability], sheet.abilities[ability].mod];
	const weapon = {isWeapon: true, item};
	const isWithout = isOffHand && !isFull && !features.some(it => it.isOffHandFull);
	const damage = sum([`damage.${kind}`, `damage.${kind}.${ability}`, "damage"], weapon, isWithout ? [mod[0], Math.min(0, mod[1])] : mod, [item.name, magic("bonusWeaponDamage")]);
	const faces = Math.max(0, ...special.map(it => it.faces));
	const die = dice => dice && facesOf(dice) < faces ? `1d${faces}` : dice;
	const base = kindOf(item, books);
	const mastery = has("mastery", base) ? (item.mastery ?? books.get("item", `${base}|xphb`)?.mastery)?.[0]?.split("|")[0] : null;
	return {
		id: item.id,
		name: item.name,
		item: item.isBrought ? null : item,
		from: item.from ?? null,
		kind,
		unit: isOffHand ? "bonus" : "action",
		isProficient,
		hit: sum([`attack.${kind}`, `attack.${kind}.${ability}`, "attack"], weapon, mod, ["Proficiency", isProficient ? prof : 0], [item.name, magic("bonusWeaponAttack")]),
		damage,
		dice: diceWith(die(item.dmg1), damage),
		twoHanded: item.dmg2 && hasProperty(item, "V") && !isOffHand ? diceWith(die(item.dmg2), damage) : null,
		needsBothHands: isTwoHanded(item),
		damageType: DAMAGE_TYPES[item.dmgType] ?? item.dmgType ?? "",
		otherTypes: damageTypesOf(item).slice(1).map(it => DAMAGE_TYPES[it] ?? it),
		mastery,
		range: item.range ? `${item.range} ft.` : hasProperty(item, "R") ? "10 ft." : "5 ft.",
		times: isOffHand ? 1 : most("attacks", item, 1),
		asBonus: isOffHand ? null : asBonus(item, context),
		extras: extrasFor(item.name, item, context),
		critical: criticalOf(item, kind, die(item.dmg1), context),
	};
}

function getUnarmedStrike (context) {
	const {sheet, sum, prof, most} = context;
	const special = getSpecial("unarmed", context);
	const ability = bestOf(sheet, ["str", ...special.flatMap(it => it.abilities)]);
	const faces = Math.max(0, ...special.map(it => it.faces));
	const mod = [ABILITY_NAMES[ability], sheet.abilities[ability].mod];
	const damage = sum(["damage.unarmed", "damage.melee", `damage.melee.${ability}`, "damage"], mod);
	return {
		id: "unarmed",
		name: "Unarmed strike",
		kind: "melee",
		unit: "action",
		isProficient: true,
		hit: sum(["attack.unarmed", "attack.melee", `attack.melee.${ability}`, "attack"], mod, ["Proficiency", prof]),
		damage,
		dice: faces ? diceWith(`1d${faces}`, damage) : `${Math.max(0, 1 + damage.value)}${damage.plusDice}`,
		twoHanded: null,
		damageType: "bludgeoning",
		range: "5 ft.",
		times: most("attacks", null, 1),
		asBonus: asBonus(null, context),
		extras: extrasFor("Unarmed strike", null, context),
		critical: criticalOf(null, "melee", faces ? `1d${faces}` : "", context),
	};
}

/** The attacks of the form that the character has taken: they come with their numbers. */
export const attacksOf = ({name, parts}, extras = []) => parts.filter(it => it.hit != null).map(it => {
	const [first, ...others] = it.damage ?? [];
	return {
		id: it.id,
		name: it.name,
		kind: "melee",
		unit: it.unit === "bonus" ? "bonus" : "action",
		isProficient: true,
		hit: new Total([name, it.hit]),
		damage: new Total(),
		dice: [first?.dice ?? "0", ...others.map(other => `${other.dice}`)].join(" + "),
		twoHanded: null,
		damageType: first?.type ?? "",
		range: "",
		times: 1,
		asBonus: null,
		extras,
		critical: {from: 20, dice: null},
		entries: it.entries,
	};
});
