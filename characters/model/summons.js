import {ARMOR, numberOf, ratingOf, typeOf} from "./creatures.js";
import {logEvent} from "./round.js";
import {typeOf as typeOfItem} from "./equipment.js";

/**
 * Creatures that fight or work for the character, from spells and features or added by hand. They are in `character.state.summons`:
 *   {id, name, ref, type, kind, picture, ac, hp, speed, abilities, saves, skills, prof, bulk, facts, parts, members, note, isOwn, isMount, spell, left, isMine}
 * All of it is worked out when they come (see creatures.js), with the caster's numbers of that moment. How long they stay is in lasting.js.
 * `members` are the creatures themselves, as some spells bring several of one kind: {id, damage}.
 * `isOwn` is one that the player made or changed: it is kept in `character.creatures` when it goes. So is one with `isMount`, which has other places for equipment.
 * One with `isForm` is what the character itself has turned into, see shape.js.
 * What they wear are items of the character, see slots.js and gear.js. `bulk` is how much more than a person of the same strength it can carry.
 */

/* ----- Which creatures ----- */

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
