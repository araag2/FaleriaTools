import {ABILITIES, ABILITY_NAMES, modifier, proficiencyBonus} from "./rules.js";
import {DAMAGE_TYPES, typeOf as typeOfItem} from "./equipment.js";
import {logEvent} from "./round.js";
import {shortDice} from "./dice.js";

/**
 * Creatures that fight or work for the character, from spells and features or added by hand. They are in `character.state.summons`:
 *   {id, name, ref, type, kind, picture, ac, hp, speed, abilities, saves, skills, prof, bulk, facts, parts, members, note, isOwn, isMount, spell, left, isMine}
 * All of it is worked out when they come, with the caster's numbers of that moment. How long they stay is in lasting.js.
 * `members` are the creatures themselves, as some spells bring several of one kind: {id, damage}.
 * `parts` are what they can do: {id, name, unit, entries, hit, damage: [{dice, type}], save: {ability, dc}}, with `unit` as in activation.js.
 * `isOwn` is one that the player made or changed: it is kept in `character.creatures` when it goes. So is one with `isMount`, which has other places for equipment.
 * One with `isForm` is what the character itself has turned into, see shape.js.
 * What they wear are items of the character, see slots.js and gear.js. `bulk` is how much more than a person of the same strength it can carry.
 */

/* ----- Which creatures ----- */

const numberOf = rating => rating?.includes("/") ? 1 / Number(rating.split("/")[1]) : Number(rating);
export const ratingOf = ({cr}) => numberOf(cr?.cr ?? cr);
export const typeOf = ({type}) => typeof type?.type === "string" ? type.type : typeof type === "string" ? type : null;
const tagsOf = ({type}) => (type?.tags ?? []).map(it => it.tag ?? it);

/** A link to a list of the site as a test: "challenge rating=[&0;&2]", "type=beast", "miscellaneous=!swarm" */
function readFilter (parts) {
	const get = name => parts.map(it => it.split("=")).find(([key]) => key.toLowerCase() === name)?.[1].toLowerCase();
	const most = numberOf(/&([\d/]+)\]$/.exec(get("challenge rating"))?.[1]);
	const [type, tag, source, search, other] = ["type", "tag", "source", "search", "miscellaneous"].map(get);
	return it => (!source || it.source.toLowerCase() === source) && (!search || it.name.toLowerCase().includes(search)) && (Number.isNaN(most) || ratingOf(it) <= most) && (!type || typeOf(it) === type) && (!tag || tagsOf(it).includes(tag)) && (other !== "familiar" || !!it.familiar) && !it.type?.swarmSize;
}

/** The creatures that a text names: {refs: ["bat|mm"], tests: [creature => ...]}. */
export function creaturesIn (entries) {
	const text = JSON.stringify(entries ?? []);
	const refs = [];
	const tests = [];
	for (const [, tag, inTag] of text.matchAll(/\{@(creature|filter) ([^{}]*)\}/g)) {
		const [name, second, ...more] = inTag.split("|");
		if (tag === "creature") refs.push(`${name}|${second || "mm"}`);
		else if (second === "bestiary") tests.push(readFilter(more));
	}
	for (const [box] of text.matchAll(/\{[^{}]*"type":"statblock"[^{}]*\}/g)) {
		const {tag, name, source} = JSON.parse(box);
		if (tag === "creature") refs.push(`${name}|${source}`);
	}
	return {refs: [...new Set(refs.map(it => it.toLowerCase()))], tests};
}

const ARMOR = /\bAC (?:of )?(\d+)/;
/** Whether a spell brings creatures. The books of this site mark those that do; for others, the name says it. */
export function isSummoning ({name, entries, miscTags}) {
	const isMarked = !!miscTags?.includes("SMN");
	if (!isMarked && !/^(summon|conjure|create|animate|awaken|call)\b/i.test(name)) return false;
	return Object.values(creaturesIn(entries)).some(it => it.length) || (isMarked && ARMOR.test(JSON.stringify(entries)));
}

/** A test for what people usually ride: what the books sell as a mount, what the "steed" spells bring, and what they say can wear barding. Anything else can be a mount too. */
export function readMounts (items, spells) {
	const names = new Set([
		...items.filter(it => typeOfItem(it) === "MNT").map(it => it.name.toLowerCase()),
		...spells.filter(isSteed).flatMap(it => creaturesIn(it.entries).refs.map(ref => ref.split("|")[0])),
	]);
	return ent => names.has(ent.name.toLowerCase()) || /\bbarding\b/i.test(JSON.stringify(ent.trait ?? []));
}
export const isSteed = ({name}) => /\bsteed\b/i.test(name);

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
	return {...hit && {hit: Number(hit)}, ...damage.length && {damage}, ...ability in ABILITY_NAMES && {save: {ability, dc: Number(dc ?? dcAfter ?? dcBefore)}}};
}

const UNITS = [["action", "action"], ["bonus", "bonus"], ["reaction", "reaction"], ["legendary", "other"], ["trait", "passive"]];
function readParts (ent, caster) {
	const all = UNITS.flatMap(([prop, unit]) => (ent[prop] ?? []).map(({name, entries}) => ({name, unit, entries})));
	const spells = (ent.spellcasting ?? []).map(it => ({name: it.name, unit: UNITS.find(([prop]) => prop === it.displayAs)?.[1] ?? "passive", entries: [{...it, name: undefined, type: "spellcasting"}]}));
	return [...all, ...spells].map(it => {
		const entries = fillIn(it.entries ?? [], caster);
		return {id: crypto.randomUUID(), name: `${it.name ?? ""}`.replace(/\{@\w+ ([^{}|]*)[^{}]*\}/g, "$1"), unit: it.unit, entries, ...it.unit === "passive" ? {} : readRolls(entries)};
	});
}

const BULKS = {T: 0.5, L: 2, H: 4, G: 8};
/** By its size; some count as larger for what they can carry. */
const bulkOf = ({size, trait}) => {
	const [, larger] = /considered to be a (large|huge)\b[^.]*carrying capacity/i.exec(JSON.stringify(trait ?? [])) ?? [];
	return BULKS[larger?.[0].toUpperCase() ?? size?.[0]] ?? 1;
};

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
	prof: ratingOf(ent) >= 0 ? proficiencyBonus(Math.max(1, ratingOf(ent))) : caster.prof ?? 2,
	bulk: bulkOf(ent),
	parts: readParts(ent, caster),
});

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
		parts: entries.length ? [{id: crypto.randomUUID(), name: "What it can do", unit: "passive", entries}] : [],
		isOwn: !entries.length,
	};
}

/** What it adds to a check or a saving throw. */
export const checkOf = ({abilities}, ability) => modifier(abilities[ability]);
export const saveOf = (creature, ability) => creature.saves[ability] ?? checkOf(creature, ability);
export const abilityRows = creature => ABILITIES.map(([id]) => ({id, name: ABILITY_NAMES[id], check: checkOf(creature, id), save: saveOf(creature, id)}));

/* ----- In play ----- */

const newMember = () => ({id: crypto.randomUUID(), damage: 0});
const find = ({state}, id) => state.summons.find(it => it.id === id);
export const memberName = ({name, members}, member) => members.length > 1 ? `${name} ${members.indexOf(member) + 1}` : name;
export const pointsLeft = ({hp}, {damage}) => Math.max(0, hp - damage);

/** Bring creatures: `count` of the same, which are one entry. Mounts have an entry each, as each has its own equipment. */
export function summon (character, creature, {count = 1, spell = null, left = null, isMine = false, isMount = false} = {}) {
	const {summons} = character.state;
	const isTaken = name => summons.some(it => it.name === name);
	const add = (name, size) => summons.push({...structuredClone(creature), id: crypto.randomUUID(), name, members: Array.from({length: size}, newMember), spell, left, isMine, isMount});
	if (!isMount) add(creature.name, count);
	else {
		for (let i = 0; i < count; i++) {
			let {name} = creature;
			for (let nth = 2; isTaken(name); nth++) name = `${creature.name} ${nth}`;
			add(name, 1);
		}
	}
	logEvent(character, `${count > 1 ? `${count} × ` : ""}${creature.name} appear${count > 1 ? "" : "s"}`);
}

/** Several of one kind share an entry, and then there is nobody in particular to wear things. */
export const canWear = ({members}) => members.length === 1;
/** A mount that is on its feet. */
export const canRide = it => !!it.isMount && it.members.some(member => pointsLeft(it, member) > 0);
/** Use it as a mount, or no longer. What it wears goes to the places that it then has. */
export function setMount (character, id, isMount) {
	find(character, id).isMount = isMount;
	if (character.state.riding === id) character.state.riding = null;
}

export const addMember = (character, id) => find(character, id).members.push(newMember());
/** One of several is gone. */
export function removeMember (character, id, memberId) {
	const creature = find(character, id);
	creature.members = creature.members.filter(it => it.id !== memberId);
}

/** Damage one of them, or heal it with less than 0. */
export function hurt (character, id, memberId, amount) {
	const creature = find(character, id);
	const member = creature.members.find(it => it.id === memberId);
	const name = memberName(creature, member);
	member.damage = Math.max(0, Math.min(creature.hp, Math.min(creature.hp, member.damage) + amount));
	if (!pointsLeft(creature, member) && character.state.riding === id) character.state.riding = null;
	logEvent(character, amount < 0 ? `${name}: ${-amount} hit points back` : `${name}: ${amount} damage taken${pointsLeft(creature, member) ? "" : ", and it drops"}`);
}

/** Change it, for as long as it stays and for the next time. */
export function changeCreature (character, id, fn) {
	const creature = find(character, id);
	creature.isOwn = true;
	fn(creature);
}
