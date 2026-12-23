import {ABILITIES, ABILITY_NAMES, modifier, proficiencyBonus} from "./rules.js";
import {DAMAGE_TYPES} from "./equipment.js";
import {shortDice} from "./dice.js";

/**
 * Creatures of the books, as something to play with: {name, ref, type, ac, hp, dice, abilities, saves, skills, prof, initiative, defenses, bulk, parts}.
 * `parts` are what they can do: {id, name, unit, entries, hit, damage: [{dice, type}], save: {ability, dc, isHalf}}, with `unit` as in activation.js.
 * `defenses` are {resist, immune, vulnerable}, each a list of {types, note}. With a note, such as "from nonmagical attacks", it only counts sometimes.
 * `dice` are its hit dice, and `initiative` is {bonus, mode}.
 */

/* ----- Kinds ----- */

/** "1/4" as a number */
export const numberOf = rating => rating?.includes("/") ? 1 / Number(rating.split("/")[1]) : Number(rating);
export const ratingOf = ({cr}) => numberOf(cr?.cr ?? cr);
export const typeOf = ({type}) => typeof type?.type === "string" ? type.type : typeof type === "string" ? type : null;

/* ----- Their numbers ----- */

const INDEX = Object.fromEntries(ABILITIES.map(([id, name]) => [name.toLowerCase(), id]));
/** The first number in words such as "10 + your Intelligence modifier (the homunculus has 9 Hit Dice)" or "35 (Brute only) or 25 (Flyer only)". */
function readNumber (txt, {mods = {}, mod = 0}) {
	const sum = `${txt}`.toLowerCase()
		.replace(/[-+] \d+ \([^)]*only\)/g, "")
		.replace(/\{@\w+ [^}]*\}/g, "")
		.replace(/\([^)]*\)/g, "")
		.split(/ or |,/)[0]
		.replace(/\bplus\b/g, "+")
		.replace(/your spellcasting ability modifier/g, mod)
		.replace(/your (\w+) modifier/g, (_, name) => mods[INDEX[name]] ?? 0)
		.replace(/\+\s*-/g, "-");
	return [...sum.matchAll(/([-+]?)\s*(\d+)/g)].reduce((all, [, sign, number]) => all + (sign === "-" ? -1 : 1) * Number(number), 0);
}
const armorOf = ([first] = [], caster) => typeof first === "number" ? first : first?.ac ?? readNumber(first?.special ?? 10, caster);
/** {dex: "+5"} as numbers */
const readBonuses = bonuses => Object.fromEntries(Object.entries(bonuses ?? {}).map(([key, val]) => [key, Number.parseInt(val)]).filter(([, val]) => !Number.isNaN(val)));

/** Put the caster's numbers in a text: `attack` and `dc`, and `mod` of the ability it casts with. */
function fillIn (entries, {attack, dc, mod}) {
	if (attack == null) return entries;
	const txt = JSON.stringify(entries)
		.replace(/\{@hitYourSpellAttack[^{}]*\}|your spell attack modifier(?= to hit)/g, `{@hit ${attack}}`)
		.replace(/\{@dcYourSpellSave[^{}]*\}|DC equals your spell save DC/g, `{@dc ${dc}}`)
		.replace(/your spell save DC/g, `your spell save DC (${dc})`)
		.replace(/\{@damage ([^{}|]+)\|?\} \+ your spellcasting ability modifier/g, (_, dice) => `{@damage ${dice} ${mod < 0 ? "-" : "+"} ${Math.abs(mod)}}`);
	return JSON.parse(txt);
}

/** "or half as much damage on a successful one", "{@actSaveSuccess} Half damage" */
const HALF = /\bhalf (?:as much|the|of the)? ?(?:\w+ )?damage\b/i;
const typeNamed = name => Object.values(DAMAGE_TYPES).find(it => it === name?.toLowerCase()) ?? null;
/** What can be rolled for something it does, and the save it calls for: "{@hit 5} to hit ... {@damage 1d6 + 3}) slashing damage plus 3 ({@damage 1d6}) fire damage" */
function readRolls (entries) {
	const txt = JSON.stringify(entries);
	const hit = /\{@atkr? /.test(txt) ? /\{@hit ([-+]?\d+)/.exec(txt)?.[1] : null;
	const all = [...txt.matchAll(/(?:(\w+) damage equal to )?\{@damage ([^{}|]+)[^{}]*\}\)?(?: (\w+))?/g)];
	// The first one, and what comes on top of it. Others are for something else, such as two hands
	const last = all.findIndex((it, i) => i && !/^[^.]{0,60}\bplus\b[^.]*$/.test(txt.slice(all[i - 1].index + all[i - 1][0].length, it.index)));
	const damage = (last < 0 ? all : all.slice(0, last)).map(([, before, dice, after]) => ({dice: shortDice(dice), type: typeNamed(before ?? after)}));
	// "1 piercing damage" has nothing to roll
	const [, fixed, fixedType] = /\{@h\}(\d+) (\w+) damage/.exec(txt) ?? [];
	if (fixed && !damage.length) damage.push({dice: fixed, type: typeNamed(fixedType)});
	const [, short, dc] = /\{@actSave (\w{3})\}[^{]{0,12}\{@dc (\d+)/.exec(txt) ?? [];
	const [, name, dcAfter] = /(\w+) saving throw against your spell save DC \((\d+)\)/.exec(txt) ?? [];
	const [, dcBefore, nameAfter] = /\{@dc (\d+)\} (\w+) (?:saving throw|save)/.exec(txt) ?? [];
	const ability = short ?? INDEX[(name ?? nameAfter)?.toLowerCase()];
	return {...hit && {hit: Number(hit)}, ...damage.length && {damage}, ...ability in ABILITY_NAMES && {save: {ability, dc: Number(dc ?? dcAfter ?? dcBefore), ...HALF.test(txt) && {isHalf: true}}}};
}

/** "Fire Breath {@recharge 5}" as "Fire Breath (Recharge 5–6)" */
const readName = name => `${name ?? ""}`
	.replace(/\{@recharge(?: (\d))?[^{}]*\}/g, (_, from = "6") => `(Recharge ${from === "6" ? "" : `${from}–`}6)`)
	.replace(/\{@\w+ ([^{}|]*)[^{}]*\}/g, "$1");

const UNITS = [["action", "action"], ["bonus", "bonus"], ["reaction", "reaction"], ["legendary", "other"], ["trait", "passive"]];
function readParts (ent, caster) {
	const all = UNITS.flatMap(([prop, unit]) => (ent[prop] ?? []).map(({name, entries}) => ({name, unit, entries})));
	const spells = (ent.spellcasting ?? []).map(it => ({name: it.name, unit: UNITS.find(([prop]) => prop === it.displayAs)?.[1] ?? "passive", entries: [{...it, name: undefined, type: "spellcasting"}]}));
	return [...all, ...spells].map(it => {
		const entries = fillIn(it.entries ?? [], caster);
		return {id: crypto.randomUUID(), name: readName(it.name), unit: it.unit, entries, ...it.unit === "passive" ? {} : readRolls(entries)};
	});
}

const BULKS = {T: 0.5, L: 2, H: 4, G: 8};
/** By its size; some count as larger for what they can carry. */
const bulkOf = ({size, trait}) => {
	const [, larger] = /considered to be a (large|huge)\b[^.]*carrying capacity/i.exec(JSON.stringify(trait ?? [])) ?? [];
	return BULKS[larger?.[0].toUpperCase() ?? size?.[0]] ?? 1;
};

/** ["fire", {resist: ["cold"], note: "from nonmagical attacks"}] as [{types, note}] */
const readDefense = (list, prop) => (list ?? []).flatMap(it => typeof it === "string" ? {types: [it], note: ""} : it[prop] ? {types: it[prop].filter(type => typeof type === "string"), note: [it.preNote, it.note].filter(Boolean).join(" ")} : []);
const readDefenses = ent => Object.fromEntries(["resist", "immune", "vulnerable"].map(prop => [prop, readDefense(ent[prop], prop)]));

const MODES = {adv: "Advantage", dis: "Disadvantage"};
/** From its Dexterity. Newer books add its proficiency bonus, once or twice, or give the number. */
function readInitiative ({dex, initiative: given}, prof) {
	if (typeof given === "number") return {bonus: given, mode: null};
	return {bonus: given?.initiative ?? modifier(typeof dex === "number" ? dex : 10) + (given?.proficiency ?? 0) * prof, mode: MODES[given?.advantageMode] ?? null};
}
const profOf = (ent, caster) => ratingOf(ent) >= 0 ? proficiencyBonus(Math.max(1, ratingOf(ent))) : caster.prof ?? 2;

/** A creature of the books, as it comes for a caster: {attack, dc, mod, mods, prof}, with the ability modifiers in `mods`. */
export const readCreature = (ent, caster = {}) => ({
	name: ent.name,
	ref: `${ent._versionBase_name ?? ent.name}|${ent._versionBase_source ?? ent.source}`,
	type: typeOf(ent),
	ac: armorOf(ent.ac, caster),
	hp: Math.max(1, ent.hp?.average ?? readNumber(ent.hp?.special ?? 1, caster)),
	abilities: Object.fromEntries(ABILITIES.map(([id]) => [id, typeof ent[id] === "number" ? ent[id] : 10])),
	saves: readBonuses(ent.save),
	skills: readBonuses(ent.skill),
	dice: ent.hp?.formula ?? null,
	prof: profOf(ent, caster),
	initiative: readInitiative(ent, profOf(ent, caster)),
	defenses: readDefenses(ent),
	bulk: bulkOf(ent),
	parts: readParts(ent, caster),
});

/** The armor class that a text gives. */
export const ARMOR = /\bAC (?:of )?(\d+)/;
/** One that the player describes. A spell such as Unseen Servant says in its text what little there is to know. */
export function newCreature ({name = "New creature", entries = []} = {}) {
	const find = sign => Number(sign.exec(JSON.stringify(entries))?.[1] ?? 0);
	return {
		name,
		ref: null,
		type: null,
		ac: find(ARMOR) || 10,
		hp: find(/\b(\d+) (?:hit points?|HP)\b/i) || 1,
		speed: `${find(/\bmove\b[^.]{0,30} up to (\d+) feet/i) || 30} ft.`,
		abilities: Object.fromEntries(ABILITIES.map(([id, ability]) => [id, find(new RegExp(`\\b${ability} (?:score )?of (\\d+)`, "i")) || 10])),
		saves: {},
		skills: {},
		prof: 2,
		initiative: {bonus: 0, mode: null},
		defenses: {resist: [], immune: [], vulnerable: []},
		parts: entries.length ? [{id: crypto.randomUUID(), name: "What it can do", unit: "passive", entries}] : [],
		isOwn: !entries.length,
	};
}

/** What it adds to a check or a saving throw. */
export const checkOf = ({abilities}, ability) => modifier(abilities[ability]);
export const saveOf = (creature, ability) => creature.saves[ability] ?? checkOf(creature, ability);
export const abilityRows = creature => ABILITIES.map(([id]) => ({id, name: ABILITY_NAMES[id], check: checkOf(creature, id), save: saveOf(creature, id)}));
