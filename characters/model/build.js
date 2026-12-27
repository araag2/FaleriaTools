import {Total, calculate} from "./bonuses.js";
import {activationOf} from "./activation.js";
import {classesOf} from "./character.js";
import {Reader, isRaging} from "./choices.js";
import {MAX_ATTUNED, RECHARGES, bonusesOf, dexterityLimit, isActive, isArmor, isShield, isWeapon, kindOf, matchesWeapon, readStartingEquipment, typeOf, weightOf} from "./equipment.js";
import {addMarks, readMarks} from "./marks.js";
import {canBecome, describeLevelsUpTo} from "./levels.js";
import {attacksOf, extrasFor, getAttacks} from "./attacks.js";
import {formOf, readForm, speedsOf} from "./shape.js";
import {ABILITIES, ABILITY_NAMES, POINTS, SKILLS, averageOf, describeRequirements, isBonusComplete, isStandardArray, modifier, pointsSpent, proficiencyBonus, requirementsOf, sentence} from "./rules.js";
import {effectsOn} from "./buffs.js";
import {withoutTags, writeDice} from "./dice.js";
import {placeItems} from "./slots.js";
import {readGear} from "./gear.js";
import {readSpellcasting} from "./spellcasting.js";
import {withInfusion} from "./infusions.js";

/**
 * The sheet of a character: every number with where it comes from, its features, spells, attacks, and the choices that are left.
 * It is made again after each change, and nothing in it is stored.
 */
export function build (character, books) {
	const reader = new Reader(character, books);
	const {level, classes, features} = reader;
	const isLevelZero = level === 0;
	const prof = isLevelZero ? reader.aspiration?.proficiencyBonus ?? 1 : proficiencyBonus(level);
	const start = character.items ? null : readStartingEquipment(reader); // once play has started, there is nothing to choose any more
	const {state} = character;
	const {summons} = state;
	const form = formOf(character);

	// A copy of a class feature still goes up with that class
	for (const own of character.own) features.push({kind: "own", from: "Your own", entries: [], classId: null, classLevel: classes.find(it => own.classId?.startsWith(it.id))?.level, ...own});
	for (const feature of features) {
		feature.activation ??= activationOf(feature);
		applyChanges(feature, character.changes[feature.id]);
	}
	const rawItems = character.items ?? start.items;
	const everything = rawItems.map(it => withInfusion({...it}, state.infused, features));
	const items = everything.filter(it => !it.wearer || !summons.some(({id}) => id === it.wearer));

	/* ----- Bonuses ----- */

	// What is worn becomes a part of a beast's form, and does nothing until it ends
	const worn = form ? [] : items.filter(isActive);
	const armor = worn.find(isArmor) ?? null;
	const shield = worn.find(isShield) ?? null;
	const equipment = placeItems(items);
	const hands = {main: equipment.main ?? [], off: equipment.off ?? [], ready: equipment.ready ?? []};
	const marks = readMarks(features);
	addMarks(items, [...hands.main, ...hands.off, ...hands.ready].filter(isWeapon), marks, state.marks, {kinds: reader.weaponKinds, kindOf: it => kindOf(it, books)});
	const effects = effectsOn(state);
	// Only the character's own sight gets better, not what an item or a spell gives
	const extension = Math.max(0, ...features.map(it => it.extendsDarkvision ?? 0));
	if (extension) reader.grants.push({kind: "darkvision", name: `${Math.max(60, ...reader.grants.filter(it => it.kind === "darkvision").map(it => Number(it.name) + extension))}`, from: features.find(it => it.extendsDarkvision === extension).name});
	for (const it of [...worn, ...effects]) {
		for (const kind of ["resist", "immune", "conditionImmune"]) for (const name of it[kind] ?? []) if (typeof name === "string") reader.grants.push({kind, name, from: it.name});
		if (it.darkvision) reader.grants.push({kind: "darkvision", name: `${it.darkvision}`, from: it.name});
	}
	const conditions = {
		"armor": !!armor,
		"no armor": !armor,
		"no heavy armor": !armor || typeOf(armor) !== "HA",
		"heavy armor": !!armor && typeOf(armor) === "HA",
		"light or no armor": !armor || typeOf(armor) === "LA",
		"shield": !!shield,
		"no shield": !shield,
		"form": !!form,
		"raging": isRaging(character),
		"concentrating": !!state.concentration,
		"two weapons": hands.main.some(isWeapon) && hands.off.some(isWeapon),
	};
	conditions["one weapon"] = !conditions["two weapons"];
	/** "with ..." is for a creature that is there, and "holding ..." for a weapon in hand, as a filter. */
	const holds = (when, id) => [when ?? []].flat().every(it => {
		if (it === "on") return state.on.includes(id);
		if (it.startsWith("with ")) return summons.some(({name}) => name.toLowerCase() === it.slice(5));
		if (it.startsWith("holding ")) return [...hands.main, ...hands.off].some(own => isWeapon(own) && matchesWeapon(own, it.slice(8)));
		return conditions[it];
	});
	const attuned = items.filter(it => it.reqAttune && it.isAttuned).length;
	const sheet = {abilities: {}, prof};
	const lookup = source => name => {
		if (name in ABILITY_NAMES) return sheet.abilities[name]?.mod ?? 0;
		if (name === "prof") return prof;
		if (name === "level") return level;
		if (name === "class") return source.classLevel ?? level;
		if (name === "attuned") return attuned;
		if (name === "hp") return sheet.hp?.value ?? 0;
		if (name === "pact") return sheet.spellcasting?.pact?.level ?? 0;
		if (name === "speed") return sheet.speeds?.walk.value ?? 0;
		if (name.startsWith("'")) return getColumn(classes.find(it => source.classId?.startsWith(it.id)), name.slice(1));
		return undefined;
	};
	const sources = [
		...features.map(it => ({...it, bonuses: it.bonuses ?? []})),
		...worn.map(it => ({...it, bonuses: bonusesOf(it)})),
		...effects,
	];
	/** Some only count for certain weapons. */
	const findBonuses = (target, weapon = null) => sources.flatMap(source => source.bonuses.filter(it => it.to === target && holds(it.when, source.id) && (!it.filter || (weapon && matchesWeapon(weapon, it.filter)))).map(it => ({...it, source})));
	/** [[from, value]], for the numbers that aren't added up. */
	const bonusesTo = (target, weapon = null) => findBonuses(target, weapon).filter(it => it.value !== undefined).map(({source, value, max}) => [source.name, evaluate(value, lookup(source)), max]);
	const most = (target, weapon, usual) => Math.max(usual, ...bonusesTo(target, weapon).map(([, value]) => value));
	const least = (target, weapon, usual) => Math.min(usual, ...bonusesTo(target, weapon).map(([, value]) => value));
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
	let ownCon = 0; // hit points stay as they are in another form
	for (const [id] of ABILITIES) {
		const max = Math.max(20, ...bonusesTo(`${id}.max`).map(([, value]) => value));
		const total = new Total(["Base", base[id]], ["Your bonus", bonus[id] ?? 0]);
		const raise = (from, value, limit) => total.add(from, Math.max(0, Math.min(value, limit - total.value)));
		for (const it of reader.increases) if (it.ability === id) raise(it.from, it.value, Math.max(max, it.max));
		for (const [from, value, own = 30] of bonusesTo(id)) raise(from, value, Math.max(max, own));
		for (const it of worn) if (it.ability?.static?.[id] > total.value) total.add(it.name, it.ability.static[id] - total.value);
		override(total, character.changes[`number/${id}`]);
		if (id === "con") ownCon = modifier(total.value);
		if (form && ["str", "dex", "con"].includes(id)) total.add(form.name, form.abilities[id] - total.value);
		sheet.abilities[id] = {score: total.value, mod: modifier(total.value), total, max};
	}
	const modOf = id => [ABILITY_NAMES[id], sheet.abilities[id].mod];
	/** What a creature is better at than the character counts for as long as it has its form. */
	const inForm = (total, value) => { if (value > total.value) total.add(form.name, value - total.value); return total; };
	/** What counts for checks without proficiency. A proficiency bonus is never added twice, so only the best one does. */
	const withoutProficiency = ability => ["check.other", `check.other.${ability}`].flatMap(it => bonusesTo(it)).reduce((best, it) => it[1] > best[1] ? it : best, ["", 0]);
	sheet.checks = Object.fromEntries(ABILITIES.map(([id]) => [id, sum([`check.${id}`, "check"], modOf(id), withoutProficiency(id))]));
	sheet.saves = Object.fromEntries(ABILITIES.map(([id]) => {
		const isProficient = has(reader, "save", id);
		return [id, {isProficient, total: inForm(sum([`save.${id}`, "save"], modOf(id), ["Proficiency", isProficient ? prof : 0]), form?.saves[id])}];
	}));
	sheet.concentration = sum(["concentration", "save.con", "save"], modOf("con"), ["Proficiency", sheet.saves.con.isProficient ? prof : 0]);
	const isReliable = (name, rank) => features.some(it => (!it.isSwitch || state.on.includes(it.id)) && (it.isReliable === true ? rank > 0 : it.isReliable?.includes(name)));
	if (isReliable("concentration", 0)) sheet.concentration.least = 10;
	sheet.skills = Object.fromEntries(Object.entries(SKILLS).map(([name, ability]) => {
		const rank = has(reader, "expertise", name) ? 2 : has(reader, "skill", name) ? 1 : 0;
		const total = sum([`skill.${name}`, "skill", `check.${ability}`, "check"], modOf(ability), rank ? [rank === 2 ? "Expertise" : "Proficiency", rank * prof] : withoutProficiency(ability));
		if (isReliable(name, rank)) total.least = 10;
		return [name, {ability, rank, total: inForm(total, form?.skills[name])}];
	}));
	const passive = name => sum(`passive.${name}`, ["Base", 10], [sentence(name), sheet.skills[name].total.value]);
	sheet.passives = {perception: passive("perception"), investigation: passive("investigation"), insight: passive("insight")};
	sheet.initiative = sum(["initiative", "check.dex", "check"], modOf("dex"), withoutProficiency("dex"));

	/* ----- Hit points, armor class and speed ----- */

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
	hp.add("Constitution", ownCon * Math.max(level, 1));
	sheet.hp = override(addBonuses(hp, "hp"), character.changes["number/hp"]);

	const dex = sheet.abilities.dex.mod;
	const dexLimit = armor ? dexterityLimit(armor) : 0;
	const options = form ? [new Total([form.name, form.ac])] : armor
		? [new Total([armor.name, armor.ac], ["Dexterity", dexLimit && Math.min(dex, typeOf(armor) === "MA" ? most("ac.medium", null, dexLimit) : dexLimit)])]
		: [new Total(["Base", 10], ["Dexterity", dex]), ...bonusesTo("ac.base").map(([from, value]) => new Total([from, value]))];
	const ac = options.reduce((best, it) => it.value > best.value ? it : best);
	if (shield) ac.add(shield.name, shield.ac ?? 2);
	addBonuses(ac, "ac");
	for (const [from, value] of bonusesTo("ac.min")) ac.add(from, Math.max(0, value - ac.value));
	sheet.ac = override(ac, character.changes["number/ac"]);

	const speeds = form ? speedsOf(form.speed) : {walk: 30, ...reader.speeds};
	const isTooHeavy = armor?.strength && sheet.abilities.str.score < Number(armor.strength);
	sheet.speeds = {walk: sum("speed", [form?.name ?? reader.race?.name ?? "Base", speeds.walk ?? 0], [`${armor?.name} is too heavy`, isTooHeavy ? -10 : 0])};
	for (const kind of ["fly", "swim", "climb", "burrow"]) {
		const best = Math.max(speeds[kind] ?? 0, ...bonusesTo(`speed.${kind}`).map(([, value]) => value));
		if (!best) continue;
		sheet.speeds[kind] = new Total(["Base", best]);
		for (const {source, times} of findBonuses("speed")) if (times !== undefined) sheet.speeds[kind].add(source.name, Math.floor(sheet.speeds[kind].value * times) - sheet.speeds[kind].value);
	}

	/* ----- Everything else ----- */

	/** Attacks that need no item in a hand: those of features, and of infused items that are worn. */
	const brought = [
		...features.flatMap(it => (it.attacks ?? []).filter(own => holds(own.when, it.id)).map(own => ({...own, id: `${it.id}/${own.name}`, from: it.name, ...own.dmg1.startsWith("'") && {dmg1: `1d${evaluate(own.dmg1, lookup(it))}`}}))),
		...worn.filter(it => it.attack).map(it => ({...it.attack, id: `${it.id}/${it.attack.name}`, from: it.name})),
	].map(it => ({weaponCategory: "simple", property: [], ...it, isBrought: true}));
	sheet.attacks = form ? attacksOf(form, extrasFor("", null, {features: features.filter(it => [it.roll?.when].flat().includes("form")), holds})) : getAttacks(hands, {
		sheet, features, books, prof, holds, sum, most, least, brought, grants: reader.grants, special: [...features, ...effects], evaluate: (formula, source) => evaluate(formula, lookup(source)), has: (kind, name) => has(reader, kind, name),
	});
	const readUses = it => ({id: it.id, name: it.name, ...it.uses, max: evaluate(it.uses.max, lookup(it)), ...it.uses.most && {most: evaluate(it.uses.most, lookup(it))}, pool: it.pool ?? null, classId: it.classId ?? null});
	for (const it of features) {
		if (it.form) it.becomes = readForm(it, features.filter(other => other.formMore), (formula, of) => evaluate(formula, lookup(of)));
		if (it.recover) it.recovers = {...it.recover, levels: Math.floor(evaluate(it.recover.levels, lookup(it)))};
	}
	const spellBonuses = sources.flatMap(source => source.bonuses.filter(it => SPELL_AMOUNTS.includes(it.to) && holds(it.when, source.id)).map(it => ({...it, name: source.name, classId: source.classId ?? null, value: evaluate(it.value ?? 0, lookup(source))})));
	sheet.spellcasting = readSpellcasting(reader, sheet, {sum, evaluate: formula => evaluate(formula, lookup({})), bonuses: spellBonuses, free: features.filter(it => it.freeCast && it.uses).map(it => ({name: it.freeCast, use: readUses(it)}))});
	// The charges of an item count wherever it is: a wand in the backpack also gets them back
	const {points} = sheet.spellcasting;
	const counters = character.cards.flatMap(it => it.counters ?? []).filter(it => it.max).map(({id, name, max, per}) => ({id, name, uses: {max, per}}));
	sheet.resources = [...points ? [points] : [], ...[...counters, ...features.filter(it => !points?.replaces.includes(it.id)), ...everything.filter(it => it.charges).map(it => ({...it, uses: {max: it.charges, per: RECHARGES[it.recharge] ?? "never", regain: it.rechargeAmount}}))]
		.filter(it => it.uses)
		.map(readUses)
		.filter(it => it.max > 0)];
	for (const it of features) {
		if (it.cost) it.spends = findPool(it, sheet.resources);
		if (it.again) it.renews = it.again.slot ? it.again : findPool({...it, cost: it.again}, sheet.resources);
		const {die} = sheet.resources.find(own => own.id === it.spends?.id) ?? {};
		if (it.roll || die) it.dice = readRoll(it.roll ?? {die: "pool"}, formula => evaluate(formula, lookup(it)), die);
	}
	// With one pool of points for everything, there is nothing left to turn into each other: Font of Magic goes, and Metamagic Adept only has its text
	for (const it of features.filter(own => points?.replaces.includes(own.id))) {
		if (it.gives === "slots") features.splice(features.indexOf(it), 1);
		else it.activation = character.changes[it.id]?.activation ?? "passive";
	}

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
		allItems: everything,
		rawItems,
		equipment,
		marks,
		form,
		infusions: readInfusions(features, formula => evaluate(formula.value, lookup(formula.of))),
		gear: Object.fromEntries(summons.map(it => [it.id, readGear(it, everything.filter(({wearer}) => wearer === it.id), books)])),
		load: {weight: weightOf(items), max: 15 * sheet.abilities.str.score, attuned, maxAttuned: most("attunement", null, MAX_ATTUNED)},
		statBonuses: reader.statBonuses,
		coins: start?.coins ?? character.coins,
		conditions,
		choices: reader.choices,
		missing: reader.missing,
		warnings: getWarnings(character, reader, sheet),
	};
}

const has = (reader, kind, name) => reader.grants.some(it => it.kind === kind && it.name === name);

const SPELL_AMOUNTS = ["spell.damage", "spell.healing"];

/** The dice of a feature with its numbers: {dice: "1d10 + 5", is, type, count, faces, plus}. They can be those of the pool that it spends from. */
function readRoll ({count = 1, die, plus = 0, is = null, type = null, isPerCost = false}, read, poolDie) {
	const numbers = {count: read(count), faces: die === "pool" ? Number(poolDie?.split("d")[1] ?? 0) : read(die), plus: read(plus)};
	return {dice: writeDice(numbers), is, type, isPerCost, ...numbers};
}

/** What a feature spends, if the character has it: {id, name, amount, most}, where the player picks the amount if there is a `most`, or {slot} for a spell slot. Several classes can call theirs the same, so its own class comes first. */
function findPool ({cost, classId}, resources) {
	if (cost.slot) return cost;
	const all = resources.filter(it => it.pool?.includes(cost.name));
	const pool = all.find(it => it.classId && classId?.startsWith(it.classId)) ?? all[0];
	return pool ? {id: pool.id, name: cost.name, amount: cost.amount ?? cost.amountMin ?? 1, most: cost.amountMax ?? null} : null;
}

/** The infusions that the character knows, and in how many items they can be at once. */
function readInfusions (features, read) {
	const total = key => features.filter(it => it[key]).reduce((sum, it) => sum + read({value: it[key], of: it}), 0);
	return {max: total("infuses") + total("infusesMore"), known: features.filter(it => it.infusion)};
}

/** What the player changed about a feature: `bonuses` come on top of its own. The original stays in `original`. */
function applyChanges (feature, changes) {
	if (!changes) return;
	const original = {...feature};
	Object.assign(feature, changes, {original});
	if (changes.bonuses) feature.bonuses = [...original.bonuses ?? [], ...changes.bonuses];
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
			if (requirementsOf(ent).every(group => group.some(([id, score]) => sheet.abilities[id].score >= score))) continue;
			out.push({step: "class", text: `Multiclassing with ${ent.name} needs ${describeRequirements(ent)}.`});
		}
	}
	const first = reader.classes.find(it => it.isFirst);
	if (first && !canBecome(reader.aspiration, first.ref)) out.push({step: "class", text: describeLevelsUpTo(reader.aspiration)});
	return out;
}
