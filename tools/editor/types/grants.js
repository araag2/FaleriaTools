import {CUSTOM, FormError, choice, clone, combo, field, group, integer, isObject, isSame, list, parseNumber, part, same, setKey} from "../fields.js";
import {ABILITIES, ABILITY_NAMES, ARMORS, LANGUAGES, SKILL_OPTIONS, TOOLS, WEAPONS, titled} from "./options.js";
import {TOOL_CATEGORIES, anyToolKey} from "../../../characters/model/item-kinds.js";
import {inRules, readRules, setRule} from "./effects.js";
import {ownArmorCategories, ownOptions, ownTools, ownWeapons} from "./base.js";

/** What races, classes, feats and backgrounds give a character: ability score bonuses, proficiencies, languages and speeds. */

// ----- Ability scores -----

const HOW = [
	["", "None, or explained in the text"],
	["fixed", "Fixed bonuses"],
	["choose", "Fixed bonuses, and some of choice"],
	["pair", "+2 to one and +1 to another"],
	["flexible", "+2 to one and +1 to another, or +1 to three"],
];
const WEIGHTS = {pair: [[2, 1]], flexible: [[2, 1], [1, 1, 1]]};
const isOneOf = (...hows) => ({how}) => hows.includes(how);

const weighted = (from, weights) => ({choose: {weighted: {from, weights}}});

function readBonuses (val) {
	const out = {how: "", ...Object.fromEntries(ABILITIES.map(ab => [ab, ""])), count: "", amount: "", max: "", from: [...ABILITIES]};
	if (val == null) return out;
	if (!Array.isArray(val) || !val.every(isObject)) return CUSTOM;

	const from = val[0]?.choose?.weighted?.from;
	const how = from && Object.keys(WEIGHTS).find(it => isSame(val, WEIGHTS[it].map(weights => weighted(from, weights))));
	if (how) return {...out, how, from: clone(from)};

	const {choose, max, ...fixed} = val[0] ?? {};
	const {from: chooseFrom, count, amount, ...rest} = choose ?? {from: []};
	const isSimple = val.length === 1 && Array.isArray(chooseFrom) && !Object.keys(rest).length
		&& [...Object.values(fixed), count ?? 1, amount ?? 1, max ?? 1].every(Number.isInteger) && Object.keys(fixed).every(k => ABILITIES.includes(k));
	if (!isSimple) return CUSTOM;
	const toText = num => num == null ? "" : String(num);
	for (const [k, num] of Object.entries(fixed)) out[k] = String(num);
	return {...out, how: choose ? "choose" : "fixed", count: toText(count), amount: toText(amount), max: toText(max), ...(choose ? {from: clone(chooseFrom)} : {})};
}

function writeBonuses (val) {
	if (!val.how) return undefined;
	if (val.how !== "fixed" && !val.from.length) throw new FormError("Ability scores: tick at least one that can be raised.");
	if (WEIGHTS[val.how]) return WEIGHTS[val.how].map(weights => weighted(clone(val.from), weights));
	const out = {};
	const put = (to, key, label) => setKey(to, key, parseNumber(val[key], label, {isInteger: true}));
	for (const ab of ABILITIES) put(out, ab, `${ab.toUpperCase()} bonus`);
	if (val.how === "choose") {
		out.choose = {from: clone(val.from)};
		put(out.choose, "count", "How many");
		put(out.choose, "amount", "Raised by");
	}
	put(out, "max", "Up to a score of");
	if (!Object.keys(out).length) throw new FormError("Ability scores: fill in at least one bonus.");
	return [out];
}

/** Ability score bonuses: fixed ones, ones of choice, or both. */
export const abilityBonuses = () => group("ability", "Ability score bonuses", [
	part("how", "Ability score bonuses", choice(HOW), {isWide: true}),
	...ABILITIES.map(ab => part(ab, ab.toUpperCase(), integer, {isShort: true, placeholder: "0", isShown: isOneOf("fixed", "choose")})),
	part("count", "How many to choose", integer, {placeholder: "1", isShown: isOneOf("choose")}),
	part("amount", "Each raised by", integer, {placeholder: "1", isShown: isOneOf("choose")}),
	part("max", "Up to a score of", integer, {placeholder: "20", isShown: isOneOf("fixed", "choose")}),
	{id: "from", label: "Can be chosen", widget: "checks", options: ABILITY_NAMES, blank: ABILITIES, isShown: isOneOf("choose", "pair", "flexible")},
], {
	isWide: true,
	read: ent => readBonuses(ent.ability),
	write: (out, val) => setKey(out, "ability", writeBonuses(val)),
});

/**
 * What players can do instead of the usual +2/+1 or +1/+1/+1: a larger bonus to one stat, out of some. The character app offers it, and the site adds it to the text.
 * In the rules, it is {"statBonuses": [{"con": 3}, {"str": 3}]}.
 */
export const statBonuses = () => inRules(group("statBonuses", "Or instead of those", [
	part("amount", "Or instead of those, players can give", integer, {isShort: true, placeholder: "e.g. 3"}),
	{id: "to", label: "to one of", widget: "checks", options: ABILITY_NAMES, blank: [], isShown: ({amount}) => !!amount.trim()},
], {
	isWide: true,
	read: ({statBonuses: val}) => {
		if (val == null) return {amount: "", to: []};
		const pairs = val.map(it => Object.entries(it));
		const [[[, amount]]] = pairs;
		const to = ABILITIES.filter(ab => pairs.some(([[it]]) => it === ab));
		return Number.isInteger(amount) && isSame(val, to.map(ab => ({[ab]: amount}))) ? {amount: String(amount), to} : CUSTOM;
	},
	write: (out, {amount, to}) => {
		const num = parseNumber(amount, "The bonus instead", {isInteger: true});
		if (num && !to.length) throw new FormError("Ability scores: tick the stats that can get the bonus instead.");
		setKey(out, "statBonuses", num ? ABILITIES.filter(ab => to.includes(ab)).map(ab => ({[ab]: num})) : null);
	},
}));

// ----- Proficiencies: [{"common": true, "anyStandard": 1, "choose": {"from": [...], "count": 2}}] -----

const nameOf = key => titled([key.split("|")[0]])[0][1];

function describeGrant (val) {
	if (typeof val === "string") return nameOf(val);
	const [[key, num]] = Object.entries(val);
	return key === "choose" && Array.isArray(num.from) ? `${num.count ?? 1} of: ${num.from.map(it => typeof it === "string" ? nameOf(it) : "...").join(", ")}` : `${num} × ${key}`;
}

const readGrants = val => {
	if (val == null) return [];
	return Array.isArray(val) && val.length === 1 && isObject(val[0]) ? Object.entries(val[0]).map(([k, v]) => v === true ? k : {[k]: clone(v)}) : CUSTOM;
};

/** The names and "any" choices of one kind, as chips. `any` are [key, singular, plural] of what can be left to the player, and `opts` more for the field. */
const grants = (id, label, options, any = [], opts = {}) => {
	const names = options.map(([key]) => key);
	return field(id, label, list([
		...options,
		...[1, 2, 3].flatMap(num => any.map(([key, one, many]) => [{[key]: num}, `${num} ${num > 1 ? many : one} of choice`])),
	]), {
		isWide: true,
		describe: describeGrant,
		read: ent => readGrants(ent[id]),
		write: (out, val, orig) => {
			const known = [...names, ...Object.keys(orig[id]?.[0] ?? {})];
			setKey(out, id, val.length ? [Object.assign({}, ...val.map(it => {
				if (typeof it !== "string") return it;
				// The site wants to know where a name of your own is from
				const key = it.toLowerCase();
				return {[known.includes(key) || key.includes("|") || !out.source ? key : `${key}|${out.source}`]: true};
			}))] : null);
		},
		...opts,
	});
};

/** Tools of choice from a category of Faleria. The format of the books doesn't know them, so they are in the rules. */
const FALERIA_TOOLS = TOOL_CATEGORIES.map(([id]) => [anyToolKey(id), `${id} tool`, `${id} tools`]);
/** What can be left to the player, as [key, singular, plural]. */
export const ANY_TOOLS = [
	["any", "tool", "tools"],
	...FALERIA_TOOLS,
	["anyArtisansTool", "artisan's tool", "artisan's tools"],
	["anyMusicalInstrument", "musical instrument", "musical instruments"],
	["anyGamingSet", "gaming set", "gaming sets"],
];
const isOfFaleria = val => typeof val !== "string" && FALERIA_TOOLS.some(([key]) => key in val);

export const languages = () => grants("languageProficiencies", "Languages", [...LANGUAGES, ["other", "One other language"]], [
	["anyStandard", "standard language", "standard languages"],
	["any", "language", "languages"],
], {moreOptions: ownOptions("language", ({ent, source}) => `${ent.name}|${source}`.toLowerCase())});
const toolGrants = () => grants("toolProficiencies", "Tools", [...TOOLS, ["musical instrument", "Musical instrument"], ["gaming set", "Gaming set"]], ANY_TOOLS, {moreOptions: ownTools()});
export const tools = () => {
	const spec = toolGrants();
	return {
		...spec,
		keys: [spec.id, "foundryFlags"],
		read: ent => {
			const [usual, own] = [spec.read(ent), spec.read(readRules(ent))];
			return usual === CUSTOM || own === CUSTOM || !own.every(isOfFaleria) ? CUSTOM : [...usual, ...own];
		},
		write: (out, val, orig) => {
			spec.write(out, val.filter(it => !isOfFaleria(it)), orig);
			const own = {};
			spec.write(own, val.filter(isOfFaleria), {});
			setRule(out, spec.id, own[spec.id]);
		},
	};
};
/** Where all of them are in the rules anyway. */
export const toolsInRules = toolGrants;
export const weapons = () => grants("weaponProficiencies", "Weapons", WEAPONS, [], {moreOptions: ownWeapons()});
export const armors = () => grants("armorProficiencies", "Armor", ARMORS, [], {moreOptions: database => ownArmorCategories(database).filter(([it]) => !ARMORS.some(([known]) => known === it)).map(([it, label]) => [it, `${label} armor`])});

/** The weapons, tools and languages of custom books that an entry gives proficiency with ("bear claw|fbg"), see `pointers` in base.js. */
export const grantPointers = ent => [["weaponProficiencies", ["item", "baseitem"]], ["toolProficiencies", ["item", "baseitem"]], ["languageProficiencies", ["language"]]].flatMap(([key, props]) => (Array.isArray(ent[key]) ? ent[key] : []).flatMap((given, i) => Object.keys(given).filter(it => it.includes("|")).flatMap(ref => {
	const [name, source] = ref.split("|");
	const move = (...to) => { ent[key][i] = Object.fromEntries(Object.entries(ent[key][i]).map(([k, v]) => [k === ref ? to.join("|").toLowerCase() : k, v])); };
	return props.map(prop => ({prop, name, source, move}));
})));

/** Skills: always these, plus a number of choice, from some or from any. `read` and `store` say where they are kept. */
export function skillChoices (id, {read, store, isFixed = true, ...opts}) {
	return group(id, "Skills", [
		...(isFixed ? [part("fixed", "Proficient in", list(SKILL_OPTIONS), {symbols: "skill", isWide: true})] : []),
		part("count", isFixed ? "And choose" : "Choose", integer, {isShort: true, placeholder: "0"}),
		part("from", "From these skills", list(SKILL_OPTIONS), {symbols: "skill", isGrow: true, placeholder: "Any skill"}),
	], {
		isWide: true,
		read: ent => {
			const all = readGrants(read(ent));
			if (all === CUSTOM) return CUSTOM;
			const {any, choose, ...rest} = Object.assign({}, ...all.filter(isObject));
			const isSimple = !Object.keys(rest).length && !(any && choose) && (any == null || Number.isInteger(any)) && (!choose || (Object.keys(choose).every(k => ["from", "count"].includes(k)) && Array.isArray(choose.from)));
			const fixed = all.filter(it => typeof it === "string");
			if (!isSimple || (fixed.length && !isFixed)) return CUSTOM;
			return {...(isFixed ? {fixed} : {}), count: String(any ?? (choose ? choose.count ?? 1 : "")), from: clone(choose?.from ?? [])};
		},
		write: (out, {fixed = [], count, from}, orig) => {
			const num = parseNumber(count, "Skills to choose", {isInteger: true, isRequired: !!from.length});
			const before = read(orig)?.[0]?.choose;
			const val = Object.fromEntries(fixed.map(it => [it.toLowerCase(), true]));
			if (num && from.length) val.choose = {from: from.map(it => it.toLowerCase()), ...(num === 1 && before && !("count" in before) ? {} : {count: num})};
			else if (num) val.any = num;
			store(out, Object.keys(val).length ? [val] : undefined);
		},
		...opts,
	});
}
export const skills = () => skillChoices("skillProficiencies", {read: ent => ent.skillProficiencies, store: (out, val) => setKey(out, "skillProficiencies", val)});

// ----- Speed: 30, or {"walk": 30, "fly": true}, where true is "equal to your walking speed" -----

const SPEEDS = ["walk", "fly", "swim", "climb", "burrow"];
const SAME = "as walking";

export const speeds = () => group("speed", "Speed in feet", titled(SPEEDS).map(([id, label]) => id === "walk"
	? part(id, label, integer, {isShort: true})
	: part(id, label, combo(same([SAME])), {isShort: true, placeholder: ""})), {
	isWide: true,
	isLabelled: true,
	read: ({speed: val}) => {
		const all = isObject(val) ? val : val == null ? {} : {walk: val};
		const isSimple = Object.entries(all).every(([k, v]) => SPEEDS.includes(k) && (Number.isInteger(v) || (v === true && k !== "walk")));
		return isSimple ? Object.fromEntries(SPEEDS.map(k => [k, all[k] == null ? "" : all[k] === true ? SAME : String(all[k])])) : CUSTOM;
	},
	write: (out, val, {speed: orig}) => {
		const all = {};
		for (const [k, label] of titled(SPEEDS)) setKey(all, k, val[k].trim().toLowerCase() === SAME ? true : parseNumber(val[k], `${label} speed`, {isInteger: true}));
		setKey(out, "speed", isSame(Object.keys(all), ["walk"]) && !isObject(orig) ? all.walk : all);
	},
});
