import {ABILITIES, ABILITY_NAMES} from "./rules.js";
import {DAMAGE_TYPES} from "./equipment.js";
import {readDice, shortDice} from "./dice.js";

/**
 * What creatures do is only a text in the books: "{@atk mw} {@hit 5} to hit, ... {@h}7 ({@damage 1d8 + 3}) slashing damage".
 * This reads the numbers in it, puts other ones in their place, and gives the text as people write it, and back.
 */

export const INDEX = Object.fromEntries(ABILITIES.map(([id, name]) => [name.toLowerCase(), id]));

/* ----- Reading the numbers ----- */

/** "or half as much damage on a successful one", "{@actSaveSuccess} Half damage" */
export const HALF = /\bhalf (?:as much|the|of the)? ?(?:\w+ )?damage\b/i;
const typeNamed = name => Object.values(DAMAGE_TYPES).find(it => it === name?.toLowerCase()) ?? null;

/** "7 ({@damage 1d8 + 3}) slashing", wherever it is in a text: [{at, length, dice, type, before}]. `before` is a type that comes first: "Fire damage equal to {@damage 1d6}". */
const findDice = txt => [...txt.matchAll(/(?:\d+ \(|(\w+) damage equal to )?\{@damage ([^{}|]+)[^{}]*\}\)?(?: (\w+))?/g)].map(it => {
	const [all, before, dice, after] = it;
	const type = typeNamed(before ?? after);
	return {at: it.index, length: all.length - (after && (before || !type) ? after.length + 1 : 0), dice: shortDice(dice), type, before};
});
/** "{@h}1 piercing damage" has nothing to roll. */
const findFixed = txt => [...txt.matchAll(/(?<=\{@h\})(\d+) (\w+)(?= damage)/g)].slice(0, 1).map(it => ({at: it.index, length: it[0].length, dice: it[1], type: typeNamed(it[2])}));
/** The first damage, and what comes on top of it. Others are for something else, such as two hands. */
function findDamage (txt) {
	const isOnTop = (it, before) => /^[^.]{0,60}\bplus\b[^.]*$/.test(txt.slice(before.at + before.length, it.at));
	const dice = findDice(txt);
	const fixed = findFixed(txt).filter(it => !dice.length || isOnTop(dice[0], it));
	const all = [...fixed, ...dice];
	const last = all.findIndex((it, i) => i && !isOnTop(it, all[i - 1]));
	return last < 0 ? all : all.slice(0, last);
}

/** What can be rolled for something it does, and the save it calls for: {hit, damage: [{dice, type}], save: {ability, dc, isHalf}}, each only if there is one. */
export function readRolls (entries) {
	const txt = JSON.stringify(entries);
	const hit = /\{@atkr? /.test(txt) ? /\{@hit ([-+]?\d+)/.exec(txt)?.[1] : null;
	const damage = findDamage(txt).map(({dice, type}) => ({dice, type}));
	const [, short, dc] = /\{@actSave (\w{3})\}[^{]{0,12}\{@dc (\d+)/.exec(txt) ?? [];
	const [, name, dcAfter] = /(\w+) saving throw against your spell save DC \((\d+)\)/.exec(txt) ?? [];
	const [, dcBefore, nameAfter] = /\{@dc (\d+)\} (\w+) (?:saving throw|save)/.exec(txt) ?? [];
	const ability = short ?? INDEX[(name ?? nameAfter)?.toLowerCase()];
	return {...hit && {hit: Number(hit)}, ...damage.length && {damage}, ...ability in ABILITY_NAMES && {save: {ability, dc: Number(dc ?? dcAfter ?? dcBefore), ...HALF.test(txt) && {isHalf: true}}}};
}

/* ----- Other numbers ----- */

/** What dice give on average, as the books round it. */
export const averageOf = dice => {
	const {dice: all, plus} = readDice(dice);
	return Math.max(0, Math.floor(all.reduce((sum, {count, faces, sign}) => sum + sign * count * (faces + 1) / 2, plus)));
};
const writeDamage = ({dice, type}) => `${/d/.test(dice) ? `${averageOf(dice)} ({@damage ${dice}})` : `{@damage ${dice}}`}${type ? ` ${type}` : ""}`;
const sentenceAfter = (txt, more) => `${txt}${!txt || /\s$/.test(txt) ? "" : " "}${more}`;

/** Change the first text in it. What a creature does nearly always starts with one, and new sentences go to its end. */
const changeText = (entries, fn) => {
	const at = entries.findIndex(it => typeof it === "string");
	return at < 0 ? [fn(""), ...entries] : entries.with(at, fn(entries[at]));
};
const changeAll = (entries, fn) => JSON.parse(fn(JSON.stringify(entries)));

/** Another bonus to hit. A text without one becomes an attack. */
export const setHit = (entries, hit) => readRolls(entries).hit == null
	? changeText(entries, txt => `{@atk mw} {@hit ${hit}} to hit. ${txt}`.trim())
	: changeAll(entries, txt => txt.replace(/\{@hit [-+]?\d+/, `{@hit ${hit}`));

/** Another save: {ability, dc}. */
export function setSave (entries, {ability, dc}) {
	const {save} = readRolls(entries);
	const name = ABILITY_NAMES[ability];
	if (!save) return changeText(entries, txt => sentenceAfter(txt, `The target must succeed on a {@dc ${dc}} ${name} saving throw.`));
	const was = ABILITY_NAMES[save.ability];
	return changeAll(entries, txt => txt
		.replaceAll(`{@dc ${save.dc}}`, `{@dc ${dc}}`)
		.replaceAll(`{@actSave ${save.ability}}`, `{@actSave ${ability}}`)
		.replaceAll(new RegExp(`\\b${was}(?= saving throw| save)`, "g"), name));
}

/** Other damage in place `at`: {dice, type}, or null for none. One place further than there is adds some. */
export function setDamage (entries, at, damage) {
	const txt = JSON.stringify(entries);
	const all = findDamage(txt);
	const it = all[at];
	const replace = (from, length, more) => JSON.parse(txt.slice(0, from) + more + txt.slice(from + length));
	if (it) {
		if (damage) return replace(it.at, it.length, it.before ? `${damage.type ?? it.before} damage equal to {@damage ${damage.dice}}` : writeDamage(damage));
		// "plus 5 ({@damage 2d4}) Fire damage"
		const before = /,? plus $/.exec(txt.slice(0, it.at))?.[0].length ?? 0;
		const after = /^ damage/.exec(txt.slice(it.at + it.length))?.[0].length ?? 0;
		return at ? replace(it.at - before, it.length + before + after, "") : replace(it.at, it.length, "0");
	}
	if (!damage) return entries;
	if (all.length) {
		const last = all.at(-1);
		const end = last.at + last.length + (/^ damage/.exec(txt.slice(last.at + last.length))?.[0].length ?? 0);
		return replace(end, 0, ` plus ${writeDamage(damage)} damage`);
	}
	const {hit, save} = readRolls(entries);
	return changeText(entries, old => sentenceAfter(old, hit != null ? `{@h}${writeDamage(damage)} damage.` : save ? `On a failed save, it takes ${writeDamage(damage)} damage.` : `It deals ${writeDamage(damage)} damage.`));
}

/* ----- As people write it ----- */

const RANGES = {m: "Melee", r: "Ranged", mw: "Melee Weapon", rw: "Ranged Weapon", ms: "Melee Spell", rs: "Ranged Spell"};
/** "mw,rw" as "Melee or Ranged Weapon" */
const attackName = kinds => {
	const [first, second] = kinds.split(",").map(it => RANGES[it] ?? "Melee");
	return second ? `${first.split(" ")[0]} or ${second}` : first;
};
const ATTACKS = ["mw,rw", "ms,rs", "m,r", "mw", "rw", "ms", "rs", "m", "r"];
const ORDINALS = {1: "First ", 2: "Second ", 3: "Third "};

const WORDS = {
	atk: kinds => `${attackName(kinds)} Attack:`,
	atkr: kinds => `${attackName(kinds)} Attack Roll:`,
	h: () => "Hit: ",
	hom: () => "Hit or Miss: ",
	hit: bonus => `${/^[-+]/.test(bonus) ? "" : "+"}${bonus}`,
	dc: number => `DC ${number}`,
	actSave: ability => `${ABILITY_NAMES[ability]} Saving Throw:`,
	actSaveFail: nth => `${ORDINALS[nth] ?? ""}Failure:`,
	actSaveSuccess: () => "Success:",
	actSaveSuccessOrFail: () => "Failure or Success:",
	actTrigger: () => "Trigger:",
	actResponse: dash => dash ? "Response—" : "Response:",
	recharge: (from = "6") => `(Recharge ${from === "6" ? "" : `${from}–`}6)`,
};
/** A text of the books without its tags: "Melee Weapon Attack: +5 to hit". */
export function toWords (txt) {
	let out = txt;
	// Tags can be in others
	for (let was = null; was !== out;) {
		was = out;
		out = out.replace(/\{@(\w+)(?: ([^{}]*))?\}/g, (_, tag, more) => {
			const [name, , shown] = (more ?? "").split("|");
			return WORDS[tag]?.(more?.split("|")[0]) ?? shown ?? name;
		});
	}
	return out;
}

const CONDITIONS = "blinded|charmed|deafened|frightened|grappled|incapacitated|invisible|paralyzed|petrified|poisoned|prone|restrained|stunned|unconscious";
const NAMES = Object.values(ABILITY_NAMES).join("|");
/** And back: what can be rolled, and the conditions, become tags again. */
export function toTags (words) {
	let out = words;
	for (const kinds of ATTACKS) {
		out = out.replaceAll(`${attackName(kinds)} Attack Roll:`, `{@atkr ${kinds}}`).replaceAll(`${attackName(kinds)} Attack:`, `{@atk ${kinds}}`);
	}
	return out
		.replace(new RegExp(`\\b(${NAMES}) Saving Throw:`, "g"), (_, name) => `{@actSave ${INDEX[name.toLowerCase()]}}`)
		.replace(/\bFailure or Success:/g, "{@actSaveSuccessOrFail}")
		.replace(/\b(?:(First|Second|Third) )?Failure:/g, (_, nth) => `{@actSaveFail${nth ? ` ${Object.keys(ORDINALS).find(it => ORDINALS[it].trim() === nth)}` : ""}}`)
		.replace(/\bSuccess:/g, "{@actSaveSuccess}")
		.replace(/\bTrigger:/g, "{@actTrigger}")
		.replace(/\bResponse:/g, "{@actResponse}")
		.replace(/\bResponse—/g, "{@actResponse d}")
		.replace(/\bHit or Miss: ?/g, "{@hom}")
		.replace(/\bHit: ?/g, "{@h}")
		.replace(/(?<=\{@atkr [^{}]*\} ?)([-+]?\d+)\b|([-+]\d+)(?= to hit\b)/g, (_, a, b) => `{@hit ${(a ?? b).replace("+", "")}}`)
		.replace(/\bDC (\d+)\b/g, "{@dc $1}")
		.replace(/\b\d*d\d+(?:\s*[+\-−×]\s*\d+(?!d))*\b/g, (dice, at, all) => `{@${/^[^.]*?\bdamage\b/.test(all.slice(at + dice.length)) ? "damage" : "dice"} ${dice.replace(/−/g, "-")}}`)
		.replace(new RegExp(`\\b(?:${CONDITIONS})\\b`, "gi"), "{@condition $&}");
}
