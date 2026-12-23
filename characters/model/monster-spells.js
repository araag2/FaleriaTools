import {ABILITY_NAMES, modifier, spellLevelName} from "./rules.js";
import {HALF, readRolls, toWords} from "./creature-text.js";
import {readSpellDice} from "./spellcasting.js";
import {repeatDice} from "./dice.js";

/**
 * The spells that a creature of the books casts, from an entry of its `spellcasting`:
 *   {casting: {ability, dc, attack, mod, level}, groups: [{id, label, max, isEach, level, spells: [{ref, name, note, level}]}]}
 * `max` is how often a group can be used, or null without a limit. With `isEach`, that is for every spell of it, and otherwise for all together.
 * `level` is the level that a spell is cast at, if the creature says it.
 */

/** What the groups are called, by their name in the books. */
const PERS = {
	constant: () => "Always",
	will: () => "At will",
	recharge: from => `Recharge ${from === "6" ? "" : `${from}–`}6`,
	legendary: count => `${count} legendary action${count === "1" ? "" : "s"}`,
	charges: count => `${count} charge${count === "1" ? "" : "s"}`,
	rest: count => `${count}/rest`,
	restLong: count => `${count}/long rest`,
	daily: count => `${count}/day`,
	weekly: count => `${count}/week`,
	monthly: count => `${count}/month`,
	yearly: count => `${count}/year`,
};
/** Those that say how often, and not how much one use costs. */
const LIMITS = ["rest", "restLong", "daily", "weekly", "monthly", "yearly"];

/** "{@spell Fireball|XPHB} (level 4 version)". One line can have several. */
function readSpells (list) {
	return list.flatMap(it => {
		const txt = typeof it === "string" ? it : it.entry ?? "";
		const all = [...txt.matchAll(/\{@spell ([^{}|]+)(?:\|([^{}|]*))?(?:\|([^{}]*))?\}/g)];
		const note = toWords(txt.replace(/\{@spell [^{}]+\}/g, "")).replace(/^[\s,*(]+|[\s,*)]+$/g, "");
		const [, level] = /\blevel (\d)|(?:at|as a) (\d)\w\w[- ]level/i.exec(note)?.filter(Boolean) ?? [];
		if (!all.length) return [{ref: null, name: toWords(txt), note: "", level: null}];
		return all.map(([, name, source, shown]) => ({ref: `${name}|${source || "PHB"}`, name: shown || name, note, level: level ? Number(level) : null}));
	});
}

/** The numbers in the text above its spells: "spell save DC 14, +6 to hit". */
function readNumbers ({headerEntries}) {
	const txt = JSON.stringify(headerEntries ?? []);
	const read = sign => { const [, number] = sign.exec(txt) ?? []; return number ? Number(number) : null; };
	return {dc: read(/\{@dc (\d+)/), attack: read(/\{@hit \+?(-?\d+)/), level: read(/\b(\d+)(?:st|nd|rd|th)-level (?:\w+ )?(?:spell)?caster/)};
}

/** `ent` is the creature, with its proficiency bonus as `prof` and its challenge as `rating`: what a text leaves out follows from those, or from its main spells. */
export function readMonsterSpells (entry, ent, {prof, rating}) {
	const all = [entry, ...ent.spellcasting ?? []].map(readNumbers);
	const find = key => all.find(it => it[key] != null)?.[key];
	const ability = entry.ability in ABILITY_NAMES ? entry.ability : "cha";
	const mod = modifier(typeof ent[ability] === "number" ? ent[ability] : 10);
	const bonus = prof + mod;
	const dc = find("dc") ?? 8 + bonus;
	const casting = {ability, mod, dc, attack: find("attack") ?? (find("dc") ? dc - 8 : bonus), level: find("level") ?? Math.max(1, Math.floor(rating || 1))};

	const groups = Object.entries(PERS).flatMap(([per, label]) => {
		const lists = Array.isArray(entry[per]) ? {"": entry[per]} : entry[per] ?? {};
		return Object.entries(lists).map(([key, list]) => {
			const count = key.replace("e", "");
			const isEach = key.endsWith("e");
			return {id: `${per}/${key}`, label: `${label(count)}${isEach && list.length > 1 ? " each" : ""}`, max: LIMITS.includes(per) ? Number(count) : null, isEach, level: null, spells: readSpells(list)};
		});
	});
	const slots = Object.entries(entry.spells ?? {}).map(([level, {slots: max = null, lower, spells}]) => ({
		id: `slots/${level}`,
		label: level === "0" ? "Cantrips" : lower ? `${spellLevelName(lower).replace(" level", "")}–${spellLevelName(level)}` : spellLevelName(level),
		max,
		isEach: false,
		level: Number(level),
		spells: readSpells(spells),
	}));
	return {casting, groups: [...groups, ...slots].filter(it => it.spells.length)};
}

/** The damage of a spell that isn't all in its first dice: "{@damage 2d8} bludgeoning damage and {@damage 4d6} cold damage" */
const readTogether = ({entries}) => {
	const txt = JSON.stringify(entries ?? []).replace(/(damage) and (?=\{@damage )/g, "$1 plus ");
	return readRolls([txt]).damage ?? [];
};

/**
 * A spell as something to roll, like a part of a creature: {id, name, hit, damage, save, kind, times}. Without numbers, there is nothing to roll.
 * `level` is the one that it is cast at. `times` is how many attacks it is: darts that always hit are rolled together.
 */
export function spellAsPart (spell, {casting, id, level = spell.level}) {
	const {dc, attack, mod, level: casterLevel} = casting;
	const dice = readSpellDice(spell, casterLevel, mod, level);
	const [first, ...others] = dice?.isHealing ? [] : readTogether(spell);
	const [save] = spell.savingThrow ?? [];
	const isAttack = !!spell.spellAttack?.length;
	const times = dice?.times ?? 1;
	const amount = dice?.dice.replaceAll("−", "-");
	const saveAbility = Object.keys(ABILITY_NAMES).find(it => ABILITY_NAMES[it].toLowerCase() === save);
	return {
		id,
		name: spell.name,
		hit: isAttack ? attack : null,
		damage: dice ? [{dice: isAttack || times === 1 ? amount : repeatDice(amount, times), type: dice.type ?? first?.type ?? null}, ...others] : [],
		save: saveAbility && !isAttack ? {ability: saveAbility, dc, isHalf: HALF.test(JSON.stringify(spell.entries))} : null,
		kind: dice?.isHealing ? "heal" : "damage",
		times: isAttack ? times : 1,
	};
}
