import {Total, calculate} from "./bonuses.js";
import {activationOf} from "./activation.js";
import {classesOf} from "./character.js";
import {Reader} from "./choices.js";
import {DAMAGE_TYPES, RECHARGES, hasProperty, isActive, isArmor, isProficientWith, isShield, isWeapon, kindOf, matchesWeapon, readStartingEquipment, typeOf, weightOf} from "./equipment.js";
import {ABILITIES, ABILITY_NAMES, POINTS, SKILLS, averageOf, isBonusComplete, isStandardArray, modifier, pointsSpent, proficiencyBonus, requirementsOf, sentence} from "./rules.js";
import {effectsOn} from "./buffs.js";
import {isTwoHanded, placeItems} from "./slots.js";
import {readSpellcasting} from "./spellcasting.js";

/**
 * The sheet of a character: every number with where it comes from, its features, spells, attacks, and the choices that are left.
 * It is made again after each change, and nothing in it is stored.
 */
export function build (character, books) {
	const reader = new Reader(character, books);
	const {level, classes, features} = reader;
	const isLevelZero = level === 0;
	const prof = isLevelZero ? reader.aspiration?.proficiencyBonus ?? 1 : proficiencyBonus(level);
	const start = readStartingEquipment(reader);
	const items = character.items ?? start.items;

	for (const own of character.own) features.push({kind: "own", from: "Your own", entries: [], classId: null, ...own});
	for (const feature of features) {
		feature.activation = activationOf(feature);
		applyChanges(feature, character.changes[feature.id]);
	}

	/* ----- Bonuses ----- */

	const worn = items.filter(isActive);
	const armor = worn.find(isArmor) ?? null;
	const shield = worn.find(isShield) ?? null;
	const equipment = placeItems(items);
	const effects = effectsOn(character.state);
	for (const it of [...worn, ...effects]) {
		for (const kind of ["resist", "immune", "conditionImmune"]) for (const name of it[kind] ?? []) if (typeof name === "string") reader.grants.push({kind, name, from: it.name});
		if (it.darkvision) reader.grants.push({kind: "darkvision", name: `${it.darkvision}`, from: it.name});
	}
	const conditions = {
		"armor": !!armor, "no armor": !armor, "no heavy armor": !armor || typeOf(armor) !== "HA", "shield": !!shield, "no shield": !shield,
	};
	const holds = (when, id) => [when ?? []].flat().every(it => it === "on" ? character.state.on.includes(id) : conditions[it]);
	const sheet = {abilities: {}, prof};
	const lookup = source => name => {
		if (name in ABILITY_NAMES) return sheet.abilities[name]?.mod ?? 0;
		if (name === "prof") return prof;
		if (name === "level") return level;
		if (name === "class") return source.classLevel ?? level;
		if (name === "speed") return sheet.speeds?.walk.value ?? 0;
		if (name.startsWith("'")) return getColumn(classes.find(it => source.classId?.startsWith(it.id)), name.slice(1));
		return undefined;
	};
	const sources = [
		...features.map(it => ({...it, bonuses: it.bonuses ?? []})),
		...worn.map(it => ({...it, bonuses: [...getItemBonuses(it), ...it.bonuses ?? []]})),
		...effects,
	];
	/** Some only count for certain weapons. */
	const findBonuses = (target, weapon = null) => sources.flatMap(source => source.bonuses.filter(it => it.to === target && holds(it.when, source.id) && (!it.filter || (weapon && matchesWeapon(weapon, it.filter)))).map(it => ({...it, source})));
	/** [[from, value]], for the numbers that aren't added up. */
	const bonusesTo = target => findBonuses(target).filter(it => it.value !== undefined).map(({source, value}) => [source.name, evaluate(value, lookup(source))]);
	const addBonuses = (total, targets, weapon) => {
		const all = [targets].flat().flatMap(it => findBonuses(it, weapon));
		for (const {source, value, dice, mode} of all) {
			if (dice) total.dice.push([source.name, dice]);
			else if (mode) total.modes.push([source.name, mode]);
			else if (value !== undefined) total.add(source.name, evaluate(value, lookup(source)));
		}
		for (const {source, times} of all) if (times !== undefined) total.add(source.name, Math.floor(total.value * times) - total.value);
		return total;
	};
	/** A number with the bonuses to one or more targets, or what the player set it to. */
	const sum = (targets, ...parts) => {
		const weapon = parts[0]?.isWeapon ? parts.shift().item : null;
		return override(addBonuses(new Total(...parts), targets, weapon), character.changes[`number/${[targets].flat()[0]}`]);
	};

	/* ----- Abilities, saves and skills ----- */

	const {base, bonus} = character.stats;
	for (const [id] of ABILITIES) {
		const max = Math.max(20, ...bonusesTo(`${id}.max`).map(([, value]) => value));
		const total = new Total(["Base", base[id]], ["Your bonus", bonus[id] ?? 0]);
		const raise = (from, value, limit) => total.add(from, Math.max(0, Math.min(value, limit - total.value)));
		for (const it of reader.increases) if (it.ability === id) raise(it.from, it.value, Math.max(max, it.max));
		for (const [from, value] of bonusesTo(id)) raise(from, value, Math.max(max, 30));
		for (const it of worn) if (it.ability?.static?.[id] > total.value) total.add(it.name, it.ability.static[id] - total.value);
		override(total, character.changes[`number/${id}`]);
		sheet.abilities[id] = {score: total.value, mod: modifier(total.value), total, max};
	}
	const modOf = id => [ABILITY_NAMES[id], sheet.abilities[id].mod];
	sheet.checks = Object.fromEntries(ABILITIES.map(([id]) => [id, sum([`check.${id}`, "check"], modOf(id))]));
	sheet.saves = Object.fromEntries(ABILITIES.map(([id]) => {
		const isProficient = has(reader, "save", id);
		return [id, {isProficient, total: sum([`save.${id}`, "save"], modOf(id), ["Proficiency", isProficient ? prof : 0])}];
	}));
	sheet.skills = Object.fromEntries(Object.entries(SKILLS).map(([name, ability]) => {
		const rank = has(reader, "expertise", name) ? 2 : has(reader, "skill", name) ? 1 : 0;
		const others = rank ? [] : ["skill.other", `skill.other.${ability}`];
		return [name, {ability, rank, total: sum([`skill.${name}`, "skill", `check.${ability}`, "check", ...others], modOf(ability), [rank === 2 ? "Expertise" : "Proficiency", rank * prof])}];
	}));
	const passive = name => sum(`passive.${name}`, ["Base", 10], [sentence(name), sheet.skills[name].total.value]);
	sheet.passives = {perception: passive("perception"), investigation: passive("investigation"), insight: passive("insight")};
	sheet.initiative = sum(["initiative", "check.dex", "check"], modOf("dex"));

	/* ----- Hit points, armor class and speed ----- */

	const con = sheet.abilities.con.mod;
	const hp = new Total();
	sheet.hitDice = {};
	if (isLevelZero && reader.aspiration) {
		const {faces} = reader.aspiration.hd;
		hp.add(`${reader.aspiration.ent.name} (d${faces})`, faces);
		sheet.hitDice[faces] = 1;
	}
	for (const [i, row] of character.levels.entries()) {
		const faces = books.get("class", row.class)?.hd?.faces ?? 8;
		hp.add(`Level ${i + 1} (d${faces})`, i === 0 ? faces : row.hp ?? averageOf(faces));
		sheet.hitDice[faces] = (sheet.hitDice[faces] ?? 0) + 1;
	}
	hp.add("Constitution", con * Math.max(level, 1));
	sheet.hp = override(addBonuses(hp, "hp"), character.changes["number/hp"]);

	const dex = sheet.abilities.dex.mod;
	const options = armor
		? [new Total([armor.name, armor.ac], ["Dexterity", {LA: dex, MA: Math.min(dex, armor.dexterityMax ?? 2)}[typeOf(armor)] ?? 0])]
		: [new Total(["Base", 10], ["Dexterity", dex]), ...bonusesTo("ac.base").map(([from, value]) => new Total([from, value]))];
	const ac = options.reduce((best, it) => it.value > best.value ? it : best);
	if (shield) ac.add(shield.name, shield.ac ?? 2);
	addBonuses(ac, "ac");
	for (const [from, value] of bonusesTo("ac.min")) ac.add(from, Math.max(0, value - ac.value));
	sheet.ac = override(ac, character.changes["number/ac"]);

	const speeds = {walk: 30, ...reader.speeds};
	const isTooHeavy = armor?.strength && sheet.abilities.str.score < Number(armor.strength);
	sheet.speeds = {walk: sum("speed", [reader.race?.name ?? "Base", speeds.walk], [`${armor?.name} is too heavy`, isTooHeavy ? -10 : 0])};
	for (const kind of ["fly", "swim", "climb", "burrow"]) {
		const best = Math.max(speeds[kind] ?? 0, ...bonusesTo(`speed.${kind}`).map(([, value]) => value));
		if (!best) continue;
		sheet.speeds[kind] = new Total(["Base", best]);
		for (const {source, times} of findBonuses("speed")) if (times !== undefined) sheet.speeds[kind].add(source.name, Math.floor(sheet.speeds[kind].value * times) - sheet.speeds[kind].value);
	}

	/* ----- Everything else ----- */

	const attackContext = {sheet, reader, features, sum, books, prof, lookup, holds};
	sheet.attacks = [...getArmedAttacks(equipment, attackContext), getUnarmedStrike(attackContext)];
	sheet.spellcasting = readSpellcasting(reader, sheet, sum, formula => evaluate(formula, lookup({})));
	// The charges of an item count wherever it is: a wand in the backpack also gets them back
	sheet.resources = [...features, ...items.filter(it => it.charges).map(it => ({...it, uses: {max: it.charges, per: RECHARGES[it.recharge] ?? "never", regain: it.rechargeAmount}}))]
		.filter(it => it.uses)
		.map(it => ({id: it.id, name: it.name, ...it.uses, max: evaluate(it.uses.max, lookup(it))}))
		.filter(it => it.max > 0);

	return {
		...sheet,
		level,
		classes,
		title: getTitle(character, reader),
		aspiration: reader.aspiration ?? null,
		race: reader.race ?? null,
		background: reader.background ?? null,
		features,
		grants: reader.grants,
		items,
		equipment,
		load: {weight: weightOf(items), max: 15 * sheet.abilities.str.score, attuned: items.filter(it => it.reqAttune && it.isAttuned).length},
		statBonuses: reader.statBonuses,
		coins: character.items ? character.coins : start.coins,
		conditions,
		choices: reader.choices,
		missing: reader.missing,
		warnings: getWarnings(character, reader, sheet),
	};
}

const has = (reader, kind, name) => reader.grants.some(it => it.kind === kind && it.name === name);

/** What the player changed about a feature. The original stays in `original`. */
function applyChanges (feature, changes) {
	if (!changes) return;
	feature.original = {...feature};
	Object.assign(feature, changes);
}

function override (total, change) {
	if (change?.value != null) total.add("Set by hand", change.value - total.value);
	return total;
}

/** The value of a formula. One that can't be read counts as nothing, so that a typing error never hides the sheet. */
function evaluate (formula, lookup) {
	try {
		return calculate(formula, lookup);
	} catch {
		return 0;
	}
}

const withoutTags = txt => `${txt}`.replace(/\{@\w+ ([^|}]*)[^}]*\}/g, "$1");
/** A column of the class table at the character's level in that class: a number, or the faces of a die. */
export function getColumn (cls, label) {
	if (!cls) return undefined;
	for (const table of [...cls.ent.classTableGroups ?? [], ...cls.subclass?.subclassTableGroups ?? []]) {
		const at = table.colLabels.findIndex(it => withoutTags(it).toLowerCase() === label.toLowerCase());
		if (at < 0) continue;
		const cell = table.rows?.[cls.level - 1]?.[at];
		if (typeof cell === "string") return /unlimited/i.test(cell) ? Infinity : Number.parseInt(withoutTags(cell).replace(/^\+/, "")) || 0;
		return cell?.toRoll?.[0].faces ?? cell?.value ?? cell ?? 0;
	}
	return undefined;
}

const ITEM_BONUSES = {bonusAc: "ac", bonusSavingThrow: "save", bonusSpellAttack: "spell.attack", bonusSpellSaveDc: "spell.dc", bonusAbilityCheck: "skill"};
const getItemBonuses = item => Object.entries(ITEM_BONUSES).filter(([key]) => item[key]).map(([key, to]) => ({to, value: Number(item[key])}));

/* ----- Attacks ----- */

const withSign = value => value ? ` ${value < 0 ? "−" : "+"} ${Math.abs(value)}` : "";
const diceWith = (die, total) => `${die ?? ""}${total.plusDice}${withSign(total.value)}`.trim();
const facesOf = dice => Number(/d(\d+)/.exec(dice)?.[1] ?? 0);

/** What features do for a weapon, or for unarmed strikes: [{abilities, faces}] */
const getSpecial = (features, key, {lookup, holds}, isLike = () => true) => features
	.filter(it => it[key] && holds(it[key].when, it.id) && isLike(it[key]))
	.map(it => ({abilities: it[key].abilities ?? [], faces: it[key].die ? evaluate(it[key].die, lookup(it)) : 0}));

/** With the weapons in the hands, and those at the ready that aren't the same. */
function getArmedAttacks ({main = [], off = [], ready = []}, context) {
	const [first] = main.filter(isWeapon);
	const isPair = !!first && off.some(it => isWeapon(it) && hasProperty(it, "L")) && hasProperty(first, "L");
	const all = [
		...[...main, ...ready].filter(isWeapon).map(it => getAttack(it, context)),
		...off.filter(isWeapon).map(it => getAttack(it, {...context, isOffHand: isPair})),
	];
	const keyOf = ({name, unit, dice, hit}) => [name, unit, dice, hit.value].join("|");
	return all.filter((it, i) => all.findIndex(other => keyOf(other) === keyOf(it)) === i);
}

function getAttack (item, context) {
	const {sheet, reader, features, sum, books, prof} = context;
	const isRanged = typeOf(item) === "R";
	const kind = isRanged ? "ranged" : "melee";
	const special = getSpecial(features, "weapons", context, it => !it.filter || matchesWeapon(item, it.filter));
	const abilities = [isRanged ? "dex" : "str", ...(hasProperty(item, "F") ? ["dex"] : []), ...special.flatMap(it => it.abilities)];
	const ability = abilities.reduce((best, it) => sheet.abilities[it].mod > sheet.abilities[best].mod ? it : best);
	const isProficient = isProficientWith(item, reader.grants, books);
	const magic = key => Number(item[key] ?? item.bonusWeapon ?? 0);
	const mod = [ABILITY_NAMES[ability], sheet.abilities[ability].mod];
	const weapon = {isWeapon: true, item};
	const isWithout = context.isOffHand && !features.some(it => it.isOffHandFull);
	const damage = sum([`damage.${kind}`, `damage.${kind}.${ability}`, "damage"], weapon, isWithout ? [mod[0], Math.min(0, mod[1])] : mod, [item.name, magic("bonusWeaponDamage")]);
	const faces = Math.max(0, ...special.map(it => it.faces));
	const die = dice => dice && facesOf(dice) < faces ? `1d${faces}` : dice;
	const base = kindOf(item, books);
	const mastery = has(reader, "mastery", base) ? (item.mastery ?? books.get("item", `${base}|xphb`)?.mastery)?.[0]?.split("|")[0] : null;
	return {
		id: item.id,
		name: item.name,
		item,
		kind,
		unit: context.isOffHand ? "bonus" : "action",
		isProficient,
		hit: sum([`attack.${kind}`, "attack"], weapon, mod, ["Proficiency", isProficient ? prof : 0], [item.name, magic("bonusWeaponAttack")]),
		damage,
		dice: diceWith(die(item.dmg1), damage),
		twoHanded: item.dmg2 && hasProperty(item, "V") && !context.isOffHand ? diceWith(die(item.dmg2), damage) : null,
		needsBothHands: isTwoHanded(item),
		damageType: DAMAGE_TYPES[item.dmgType] ?? item.dmgType ?? "",
		mastery,
		range: item.range ? `${item.range} ft.` : hasProperty(item, "R") ? "10 ft." : "5 ft.",
	};
}

function getUnarmedStrike (context) {
	const {sheet, features, sum, prof} = context;
	const special = getSpecial(features, "unarmed", context);
	const ability = ["str", ...special.flatMap(it => it.abilities)].reduce((best, it) => sheet.abilities[it].mod > sheet.abilities[best].mod ? it : best);
	const faces = Math.max(0, ...special.map(it => it.faces));
	const mod = [ABILITY_NAMES[ability], sheet.abilities[ability].mod];
	const damage = sum(["damage.unarmed", "damage.melee", `damage.melee.${ability}`, "damage"], mod);
	return {
		id: "unarmed",
		name: "Unarmed strike",
		kind: "melee",
		unit: "action",
		isProficient: true,
		hit: sum(["attack.unarmed", "attack.melee", "attack"], mod, ["Proficiency", prof]),
		damage,
		dice: faces ? diceWith(`1d${faces}`, damage) : `${Math.max(0, 1 + damage.value)}${damage.plusDice}`,
		twoHanded: null,
		damageType: "bludgeoning",
		range: "5 ft.",
	};
}

/* ----- Texts ----- */

function getTitle (character, reader) {
	if (!reader.level) return reader.aspiration ? `Level 0 · ${reader.aspiration.ent.name}` : "Level 0";
	return classesOf(character).map(({ref, level}) => ref ? `${nameOfClass(reader, ref)} ${level}` : `Level ${level}`).join(" / ");
}
const nameOfClass = (reader, ref) => reader.classes.find(it => it.ref === ref)?.ent.name ?? ref.split("|")[0];

/** What doesn't follow the rules. It is allowed: the table decides. [{step, text}] */
function getWarnings (character, reader, sheet) {
	const out = [];
	const {method, base, bonus} = character.stats;
	const spent = pointsSpent(base);
	if (method === "points" && spent === null) out.push({step: "stats", text: "With point buy, scores go from 8 to 15."});
	else if (method === "points" && spent > POINTS) out.push({step: "stats", text: `${spent - POINTS} points too many are spent.`});
	else if (method === "points" && spent < POINTS) out.push({step: "stats", text: `${POINTS - spent} points are left.`, isOpen: true});
	if (method === "array" && !isStandardArray(base)) out.push({step: "stats", text: "The standard array is 15, 14, 13, 12, 10 and 8.", isOpen: true});
	if (!isBonusComplete(bonus, reader.statBonuses)) out.push({step: "stats", text: "The bonus is +2 and +1, or +1 three times.", isOpen: true});
	if (reader.classes.length > 1) {
		for (const {ent} of reader.classes) {
			const groups = requirementsOf(ent);
			if (groups.every(group => group.some(([id, score]) => sheet.abilities[id].score >= score))) continue;
			out.push({step: "class", text: `Multiclassing with ${ent.name} needs ${groups.map(group => group.map(([id, score]) => `${ABILITY_NAMES[id]} ${score}`).join(" or ")).join(" and ")}.`});
		}
	}
	return out;
}
