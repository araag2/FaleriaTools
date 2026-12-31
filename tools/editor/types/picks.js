import {CUSTOM, FormError, choice, clone, field, integer, isObject, isSame, isSameText, list, parseNumber, part, setKey} from "../fields.js";
import {ANY_TOOLS} from "./grants.js";
import {ABILITY_NAMES, ARMORS, LANGUAGES, SKILL_OPTIONS, TOOLS, WEAPONS} from "./options.js";
import {inRules, readRules, setRule} from "./effects.js";
import {ownArmorCategories, ownOptions, ownTools, ownWeapons} from "./base.js";

/**
 * What players pick for their character from a list that can mix anything: "1 of smith's tools, Dwarvish and History". The format of the books can't say that,
 * so it is in the rules (see effects.js), where the character app reads it:
 *   {"picks": [{"count": 1, "from": ["tool/smith's tools", "language/dwarvish", "skill/history", "weapon/bear claw|fbg", "other/Stone sense"]}]}
 * "skill/any" and the like stand for all of a kind. Expertise is stored as the books have it: {"expertise": [{"choose": {"from": ["smith's tools"], "count": 1}}]}
 */

const KINDS = {skill: "Skill", tool: "Tool", language: "Language", weapon: "Weapon", armor: "Armor", save: "Saving throw"};
const upper = txt => txt.replace(/^./, it => it.toUpperCase());
const as = (kind, options) => options.map(([val, label]) => [`${kind}/${val}`, `${KINDS[kind]}: ${label}`]);

const OPTIONS = [
	["skill/any", "Any skill"],
	...ANY_TOOLS.map(([key, one]) => [`tool/${key}`, `Any ${one}`]),
	["language/any", "Any language"],
	["language/anyStandard", "Any standard language"],
	["weapon/any", "Any weapon"],
	...as("skill", SKILL_OPTIONS),
	...as("tool", TOOLS),
	...as("language", LANGUAGES),
	...as("weapon", WEAPONS),
	...as("armor", ARMORS),
	...as("save", ABILITY_NAMES),
];
const ownPicks = database => [
	...as("weapon", ownWeapons()(database)),
	...as("tool", ownTools()(database)),
	...as("language", ownOptions("language", ({ent, source}) => `${ent.name}|${source}`.toLowerCase())(database)),
	...as("armor", ownArmorCategories(database)).filter(([val]) => !OPTIONS.some(([it]) => it === val)),
];

const describe = val => {
	const [, kind, name] = /^(\w+)\/(.*)$/.exec(val) ?? [];
	return !kind || kind === "other" ? name ?? val : `${KINDS[kind] ?? kind}: ${upper(name.split("|")[0])}`;
};
/** Text of your own is what it says, unless it is the name of an option: "history" is the skill. */
const toPick = txt => txt.includes("/") && /^(skill|tool|language|weapon|armor|save|other)\//.test(txt) ? txt : OPTIONS.find(([, label]) => isSameText(label.replace(/^[^:]*: /, ""), txt))?.[0] ?? `other/${txt}`;

// In lists of expertise, skills and tools have only their name
const toExpertise = pick => {
	const [kind, name] = pick.split(/\/(.*)/s);
	if (!["skill", "tool"].includes(kind)) throw new FormError(`What players pick: expertise is only for skills and tools, not for "${describe(pick)}".`);
	return name === "any" ? kind === "skill" ? "anySkill" : "anyTool" : name.split("|")[0];
};
const fromExpertise = name => {
	const found = {anySkill: "skill/any", anyTool: "tool/any"}[name];
	return found ?? (typeof name !== "string" || (name.startsWith("any") && !ANY_TOOLS.some(([key]) => key === name)) ? null : `${SKILL_OPTIONS.some(([it]) => it === name) ? "skill" : "tool"}/${name}`);
};

function readPicks ({picks = [], expertise}) {
	const own = picks.map(({count = 1, from, ...rest}) => Array.isArray(from) && !Object.keys(rest).length ? {count: String(count), from: clone(from), gives: "proficiency"} : null);
	const [{choose, ...others} = {}, ...more] = expertise ?? [];
	const mastered = [choose ?? []].flat().map(({from, count = 1}) => Array.isArray(from) ? {count: String(count), from: from.map(fromExpertise), gives: "expertise"} : null);
	const all = [...own, ...mastered];
	return more.length || Object.keys(others).length || all.some(it => !it || it.from.includes(null)) ? CUSTOM : all;
}

/** Lines of "choose 1 of these". */
export const picks = () => ({
	id: "picks",
	label: "What players can pick",
	widget: "rows",
	isWide: true,
	blank: [],
	keys: ["foundryFlags"],
	addLabel: "Add a choice",
	newRow: {count: "1", from: [], gives: "proficiency"},
	hint: "Mix anything: skills, tools, languages, weapons, or words of your own. The character app lets players choose from it.",
	parts: [
		part("count", "Choose", integer, {isShort: true, placeholder: "1"}),
		part("gives", "Gives", choice([["proficiency", "Proficiency"], ["expertise", "Expertise"]]), {isShort: true}),
		part("from", "From these", list(OPTIONS), {isWide: true, describe, moreOptions: ownPicks, placeholder: "Pick or type, e.g. smith's tools, dwarvish, history"}),
	],
	read: ent => readPicks(readRules(ent)),
	write: (out, val, orig) => {
		if (isSame(val, readPicks(readRules(orig)))) return;
		const rows = val.filter(it => it.from.length).map(({count, from, gives}) => {
			from = [...new Set(from.map(toPick))];
			count = parseNumber(count, "Choose", {isInteger: true}) ?? 1;
			if (count < 1) throw new FormError("What players pick: they need to choose at least 1.");
			return {gives, count, from};
		});
		setRule(out, "picks", rows.filter(it => it.gives === "proficiency").map(({count, from}) => ({count, from})));
		const mastered = rows.filter(it => it.gives === "expertise").map(({count, from}) => ({from: from.map(toExpertise), count}));
		setRule(out, "expertise", mastered.length ? [{choose: mastered.length > 1 ? mastered : mastered[0]}] : null);
	},
});

/** The entries of custom books that can be picked, see `pointers` in base.js. */
export const pickPointers = ent => (readRules(ent).picks ?? []).flatMap(({from = []}) => from.flatMap((pick, i) => {
	const [, kind, name, source] = /^(\w+)\/([^|]+)\|(.+)$/.exec(pick) ?? [];
	const move = (...to) => { from[i] = `${kind}/${to.join("|").toLowerCase()}`; };
	return ({weapon: ["item", "baseitem"], tool: ["item", "baseitem"], language: ["language"]}[kind] ?? []).map(prop => ({prop, name, source, move}));
}));

// ----- Senses -----

/** Senses of the custom books, as creatures have them: "stonevision 60 ft." */
export const ownSenses = database => ownOptions("sense", ({ent}) => ent.name.toLowerCase())(database).flatMap(([name, label]) => [60, 120].map(feet => [`${name} ${feet} ft.`, `${label.replace(/ \([^)]*\)$/, "")} ${feet} ft.`]));

/** Those that the format of the books has no place for, in the rules: {"senses": [{"stonevision": 60}]} */
export const otherSenses = () => inRules(field("senses", "Other senses", list(["tremorsense 30 ft.", "tremorsense 60 ft.", "truesight 30 ft.", "truesight 60 ft."].map(it => [it, upper(it)])), {
	isWide: true,
	moreOptions: ownSenses,
	placeholder: "Pick or type, e.g. stonevision 60 ft.",
	read: ({senses: val}) => {
		if (val == null) return [];
		const [given, ...more] = val;
		return more.length || !isObject(given) || !Object.values(given).every(Number.isInteger) ? CUSTOM : Object.entries(given).map(([name, feet]) => `${name} ${feet} ft.`);
	},
	write: (out, val) => setKey(out, "senses", val.length ? [Object.fromEntries(val.map(txt => {
		const [, name, feet] = /^(.+?)\s+(\d+)\s*(?:ft\.?|feet)?$/i.exec(txt.trim()) ?? [];
		if (!name) throw new FormError(`Other senses: "${txt}" needs a distance, such as "${txt} 60 ft.".`);
		return [name.toLowerCase(), Number(feet)];
	}))] : null),
}));
