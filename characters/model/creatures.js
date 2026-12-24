import {ABILITIES, ABILITY_NAMES, DEFENSES, modifier, proficiencyBonus} from "./rules.js";
import {INDEX, readRolls, toWords} from "./creature-text.js";
import {readMonsterSpells} from "./monster-spells.js";

/**
 * Creatures of the books, as something to play with: {name, ref, type, ac, hp, dice, abilities, saves, skills, prof, initiative, defenses, bulk, parts}.
 * `parts` are what they can do: {id, name, unit, entries, hit, damage: [{dice, type}], save: {ability, dc, isHalf}, uses, cost, spells}, with `unit` as in activation.js.
 * A legendary action that is one of its attacks has the numbers of that, with its name as `like`.
 * `uses` are {max, per, from, inLair}, with `per` as "day", "rest" or "recharge": that is on a d6, `from` this number on. `inLair` is the maximum there, if that is another one. `cost` is for legendary actions,
 * of which there are `legendary` each round (`legendaryInLair` if it has more there), and `mythic` is what a mythic creature does at 0 hit points. `spells` are as in monster-spells.js, and `at` is where the part is in the book entry.
 * `defenses` are {resist, immune, vulnerable, conditionImmune}, each a list of {types, note}. With a note, such as "from nonmagical attacks", it only counts sometimes.
 * `dice` are its hit dice, and `initiative` is {bonus, mode}. `xp` are the experience points for it, or null, and `xpInLair` those there, if that is another number.
 */

/* ----- Kinds ----- */

/** "1/4" as a number */
export const numberOf = rating => rating?.includes("/") ? 1 / Number(rating.split("/")[1]) : Number(rating);
/** "1/4" from the two ways in which the books write it. `ratingOf` is that as a number. */
export const crOf = ({cr}) => cr?.cr ?? cr;
export const ratingOf = ent => numberOf(crOf(ent));
export const typeOf = ({type}) => typeof type?.type === "string" ? type.type : typeof type === "string" ? type : null;

const XP = {"0": 10, "1/8": 25, "1/4": 50, "1/2": 100, "1": 200, "2": 450, "3": 700, "4": 1100, "5": 1800, "6": 2300, "7": 2900, "8": 3900, "9": 5000, "10": 5900, "11": 7200, "12": 8400, "13": 10000, "14": 11500, "15": 13000, "16": 15000, "17": 18000, "18": 20000, "19": 22000, "20": 25000, "21": 33000, "22": 41000, "23": 50000, "24": 62000, "25": 75000, "26": 90000, "27": 105000, "28": 120000, "29": 135000, "30": 155000};
const readExperience = ({cr}) => ({xp: cr?.xp ?? XP[crOf({cr})] ?? null, xpInLair: cr?.xpLair ?? XP[cr?.lair] ?? null});

/* ----- Their numbers ----- */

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

/** How often something can be used is only in its name: "Fire Breath (Recharge 5–6)". */
function readUses (name) {
	const [, from] = /\(Recharge (\d)/.exec(name) ?? [];
	if (from) return {max: 1, per: "recharge", from: Number(from)};
	const [, max] = /\((\d+)\/Day/i.exec(name) ?? [];
	const [, inLair] = /\bor (\d+)\/Day in Lair/i.exec(name) ?? [];
	if (max) return {max: Number(max), per: "day", ...inLair && {inLair: Number(inLair)}};
	return /\brecharges (?:after|on) /i.test(name) ? {max: 1, per: "rest"} : null;
}

/** [where it is in the book entry, how it is used] */
export const UNITS = [["action", "action"], ["bonus", "bonus"], ["reaction", "reaction"], ["legendary", "other"], ["mythic", "mythic"], ["trait", "passive"]];
function readParts (ent, caster) {
	const all = UNITS.flatMap(([prop, unit]) => (ent[prop] ?? []).map(({name, entries}, i) => ({name, unit, entries, at: [prop, i]}))).filter(it => it.name || !isLegendary(it)); // without a name, it only says how they work
	const casts = (ent.spellcasting ?? []).map((it, i) => ({
		name: it.name,
		unit: UNITS.find(([prop]) => prop === it.displayAs)?.[1] ?? "passive",
		entries: [{...it, name: undefined, type: "spellcasting"}],
		at: ["spellcasting", i],
		spells: readMonsterSpells(it, ent, {prof: profOf(ent, caster), rating: ratingOf(ent)}),
	}));
	const parts = [...all, ...casts].map(({entries: written, name: given, unit, at, spells}) => {
		const entries = fillIn(written ?? [], caster);
		const name = toWords(given ?? "");
		const uses = spells?.groups.some(it => it.max) ? null : readUses(name);
		const [, cost] = /\((?:Costs )?(\d) Actions\)/.exec(name) ?? [];
		return {
			id: crypto.randomUUID(),
			name,
			unit,
			at,
			entries,
			...unit === "passive" ? {} : readRolls(entries),
			...uses && {uses},
			...cost && {cost: Number(cost)},
			...spells && {spells},
		};
	});
	return parts.map(it => isLegendary(it) && it.hit == null && !it.damage && !it.save ? {...it, ...likeAttack(it, parts)} : it);
}
/** Mythic actions are legendary ones too. */
export const isLegendary = ({unit}) => unit === "other" || unit === "mythic";

/** "The dragon makes a tail attack.", "makes two Bite attacks" or "makes one attack with its claws" */
const LIKE = /\bmakes (?:an?|one|two|three) (?:(?:melee |weapon )?attacks? with (?:its|her|his|their) (?<tool>[\w' -]+)|(?:\{@\w+ )?(?<name>[\w' -]+?)[^\w' -]*? attacks?\b)/i;
/** "The lich uses its Paralyzing Touch.", or without "its" in newer books */
const USES = /\buses (?:(?:its|her|his|their) )?([A-Z][\w' -]+?)(?: \([^)]*\))?(?: if available)?\./;
const plainName = txt => txt.split(" (")[0].toLowerCase().replace(/s$/, "");
function likeAttack ({entries}, parts) {
	const txt = JSON.stringify(entries);
	const {tool, name = tool} = LIKE.exec(txt)?.groups ?? {};
	const find = (named, test) => named && parts.find(it => it.unit === "action" && plainName(it.name) === plainName(named) && test(it));
	const {hit, damage, save, name: like} = find(name, it => it.hit != null) || find(USES.exec(txt)?.[1], it => it.hit != null || it.damage || it.save) || {};
	return like && {hit, like, ...damage && {damage}, ...save && {save}};
}

/** What a mythic creature does instead of dropping: {name, hp, times, isMythic, isRenewed}, as a phase (see encounter/phases.js). Null for others. */
function readMythic ({mythic, trait}) {
	if (!mythic?.length) return null;
	for (const {name, entries} of trait ?? []) {
		const txt = toWords(JSON.stringify(entries));
		const [, hp] = /\b0 hit points\b/i.test(txt) ? /(?:resets to|returns to|regains|now has|instead has) (\d+) hit points/i.exec(txt) ?? [] : [];
		if (hp) return {name: name.split(" (")[0], hp: Number(hp), times: readUses(name)?.max ?? 1, isMythic: true, isRenewed: /\brecharges\b|expended uses/i.test(txt)};
	}
	return null;
}

const BULKS = {T: 0.5, L: 2, H: 4, G: 8};
/** By its size; some count as larger for what they can carry. */
const bulkOf = ({size, trait}) => {
	const [, larger] = /considered to be a (large|huge)\b[^.]*carrying capacity/i.exec(JSON.stringify(trait ?? [])) ?? [];
	return BULKS[larger?.[0].toUpperCase() ?? size?.[0]] ?? 1;
};

/** ["fire", {resist: ["cold"], note: "from nonmagical attacks"}, {special: "damage from spells"}] as [{types, note}] */
const readDefense = (list, prop) => (list ?? []).flatMap(it => {
	if (typeof it === "string") return {types: [it], note: ""};
	if (it.special) return {types: [], note: toWords(it.special)};
	return it[prop] ? {types: it[prop].filter(type => typeof type === "string"), note: [it.preNote, it.note].filter(Boolean).join(" ")} : [];
});
const readDefenses = ent => Object.fromEntries(DEFENSES.map(prop => [prop, readDefense(ent[prop], prop)]));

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
	...readExperience(ent),
	initiative: readInitiative(ent, profOf(ent, caster)),
	defenses: readDefenses(ent),
	bulk: bulkOf(ent),
	legendary: ent.legendary?.length ? ent.legendaryActions ?? 3 : 0,
	legendaryInLair: ent.legendaryActionsLair ?? 0,
	mythic: readMythic(ent),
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
		defenses: readDefenses({}),
		parts: entries.length ? [{id: crypto.randomUUID(), name: "What it can do", unit: "passive", entries}] : [],
		isOwn: !entries.length,
	};
}

/** What it adds to a check or a saving throw. */
export const checkOf = ({abilities}, ability) => modifier(abilities[ability]);
export const saveOf = (creature, ability) => creature.saves[ability] ?? checkOf(creature, ability);
export const abilityRows = creature => ABILITIES.map(([id]) => ({id, name: ABILITY_NAMES[id], score: creature.abilities[id], check: checkOf(creature, id), save: saveOf(creature, id)}));
