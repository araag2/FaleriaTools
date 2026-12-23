import {asList, isObject, setKey} from "./fields.js";
import {mapTexts, withoutTags} from "../shared/text.js";

/**
 * A creature's spell lists ("spellcasting"), as groups of spells that can be cast equally often.
 * Nothing here touches the page (see spell-lists.js).
 */

/** How often a group of spells can be cast. `per` is what the site puts after the number: 3/day. `isShareable` ones can share their uses. */
export const USES = [
	{id: "will", label: "At will"},
	{id: "daily", label: "Per day", per: "/day", isShareable: true},
	{id: "restLong", label: "Per long rest", per: "/long rest", isShareable: true},
	{id: "rest", label: "Per rest", per: "/rest", isShareable: true},
	{id: "recharge", label: "Recharge on a d6 roll of", per: "+ on a d6"},
	{id: "cantrips", label: "Cantrips"},
	{id: "slots", label: "Spell slots"},
	{id: "constant", label: "Always active"},
	{id: "ritual", label: "As rituals"},
	{id: "legendary", label: "Legendary actions", per: " legendary actions"},
	{id: "charges", label: "Charges", per: " charges"},
	{id: "weekly", label: "Per week", per: "/week", isShareable: true},
	{id: "monthly", label: "Per month", per: "/month", isShareable: true},
	{id: "yearly", label: "Per year", per: "/year", isShareable: true},
];
const USE_BY_ID = Object.fromEntries(USES.map(it => [it.id, it]));
export const getUse = id => USE_BY_ID[id];

const SHARED_NOTE = /^The .+ spells share their uses:/;
const sharedNote = ({use, count}) => `The ${count}${getUse(use).per} spells share their uses: casting any one of them spends one of the ${count}.`;

/**
 * [{use, count, isEach, level, spells}]. `count` is a number of uses, or of slots for "slots" (null: at will).
 * With `isEach` every spell has its own uses; otherwise the group shares them.
 */
export function getGroups (list) {
	const out = [];
	for (const {id, per} of USES) {
		if (id === "cantrips" || id === "slots") continue;
		if (!per) {
			if (list[id]) out.push({use: id, spells: [...list[id]]});
			continue;
		}
		const counts = Object.entries(list[id] ?? {}).sort(([a], [b]) => parseInt(b) - parseInt(a) || a.localeCompare(b));
		for (const [key, spells] of counts) out.push({use: id, count: parseInt(key), isEach: key.endsWith("e"), spells: [...spells]});
	}
	for (const [level, {slots = null, lower, spells}] of Object.entries(list.spells ?? {})) {
		out.push(level === "0" && slots === null ? {use: "cantrips", spells: [...spells]} : {use: "slots", level: Number(level), count: slots, ...(lower ? {lower} : {}), spells: [...spells]});
	}
	return out;
}

/** Store groups in a list, and return it. Groups that are used in exactly the same way become one. */
export function setGroups (list, groups) {
	for (const {id} of USES) delete list[id];
	delete list.spells;
	const add = (to, key, spells) => { to[key] = [...new Set([...to[key] ?? [], ...spells])]; };
	for (const {use, count, isEach, level, lower, spells} of groups) {
		if (use === "cantrips" || use === "slots") {
			const slots = (list.spells ??= {})[level ?? 0] ??= {...(count != null ? {slots: count} : {}), ...(lower ? {lower} : {})};
			add(slots, "spells", spells);
		} else if (getUse(use).per) add(list[use] ??= {}, `${count}${isEach ? "e" : ""}`, spells);
		else add(list, use, spells);
	}
	// The site only says "3/day", so the text explains that the spells share it
	const notes = groups.filter(it => getUse(it.use).isShareable && !it.isEach && it.spells.length > 1).map(sharedNote);
	setKey(list, "footerEntries", [...asList(list.footerEntries).filter(it => typeof it !== "string" || !SHARED_NOTE.test(it)), ...new Set(notes)]);
	return list;
}

/** "3/day each" or "3/day, shared". */
export function describeGroup ({use, count, isEach, level}) {
	const {label, per, isShareable} = getUse(use);
	if (use === "slots") return `Level ${level}${count == null ? "" : ` (${count} slots)`}`;
	return per ? `${count}${per}${isShareable ? isEach ? " each" : ", shared" : ""}` : label;
}

// ----- One spell in a list: "{@spell fireball} (level 5 version, self only)" -----

const LEVEL = /(?:(?:cast )?(?:as an? |as |at )?(?:level (\d)|(\d)(?:st|nd|rd|th)[ -]level)(?: version| spell)?)/i;

/** {link, name, level, note}: the level it is cast at if that isn't its own. `link` is null if the spell isn't in the usual format. */
export function parseSpell (spell) {
	const [, link, star = "", rest = ""] = (typeof spell === "string" && /^(\{@spell [^{}]+\})\s*(\*?)\s*(?:\((.*)\))?$/.exec(spell)) || [];
	if (!link) return {link: null, name: withoutTags(isObject(spell) ? `${spell.entry} (not shown)` : spell), level: null, note: ""};
	const [text, a, b] = LEVEL.exec(rest) ?? [];
	const note = text ? rest.replace(text, "").replace(/^\s*[,;]\s*|\s*[,;]\s*$/g, "") : rest;
	return {link, name: `${withoutTags(link)}${star}`, star, level: text ? Number(a ?? b) : null, note: note.trim()};
}

export function makeSpell ({link, star = "", level, note}) {
	const extra = [level && `level ${level} version`, note].filter(Boolean).join(", ");
	return `${link}${star}${extra ? ` (${extra})` : ""}`;
}

// ----- The numbers in a list's introduction -----

const CASTING_ABILITIES = {int: "Intelligence", wis: "Wisdom", cha: "Charisma", con: "Constitution", str: "Strength", dex: "Dexterity"};
export const CASTING_ABILITY_OPTIONS = [[null, "None"], ...Object.entries(CASTING_ABILITIES)];
const NUMBERS = {dc: /\{@dc (\d+)\}/, hit: /\{@hit (\d+)\}/};

/** The save DC ("dc") or attack bonus ("hit") in a list's introduction, or null if it doesn't mention one. */
export const getNumber = (list, id) => NUMBERS[id].exec(JSON.stringify(list.headerEntries ?? []))?.[1] ?? null;
export const setNumber = (list, id, num) => { list.headerEntries = mapTexts(list.headerEntries ?? [], txt => txt.replace(NUMBERS[id], `{@${id} ${num}}`)); };

export function setAbility (list, ability) {
	const [from, to] = [CASTING_ABILITIES[list.ability], CASTING_ABILITIES[ability]];
	if (from && to) list.headerEntries = mapTexts(list.headerEntries ?? [], txt => txt.replaceAll(from, to));
	setKey(list, "ability", ability);
}

/** A new list for a creature that is called `name` in its text ("the mage"), with its numbers worked out. */
export function newSpellList ({name, ability, dc, hit, displayAs}) {
	const title = name[0].toUpperCase() + name.slice(1);
	return {
		name: "Spellcasting",
		type: "spellcasting",
		headerEntries: [`${title} casts one of the following spells, requiring no material components and using ${CASTING_ABILITIES[ability]} as the spellcasting ability (spell save {@dc ${dc}}, {@hit ${hit}} to hit with spell attacks):`],
		ability,
		...(displayAs === "trait" ? {} : {displayAs}),
	};
}
