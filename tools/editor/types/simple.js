import {CUSTOM, choice, combo, field, flag, group, integer, isObject, list, parseNumber, part, same, setKey, text} from "../fields.js";
import {ABILITY_NAMES, ALIGNMENTS, SIZES} from "./options.js";
import {abilityBonuses, armors, grantPointers, languages, skills, tools, weapons} from "./grants.js";
import {grantedSpellPointers, grantedSpells} from "./granted-spells.js";
import {otherSenses, pickPointers, picks} from "./picks.js";
import {effectsSection} from "./effects.js";
import {conditionList, damageList, description, filter, introField, loreSection, makeType, nameField, namedBlocks, section} from "./base.js";

/** The types with a name, a description and a few fields of their own. */

const FILTER_HINT = "Used by the site's search filters. It doesn't add them to the text, so describe them there too.";

/** `fields` are its own, next to the name. `more` are extra sections. */
const simple = ({fields = [], more = [], text: txt = [description("", {isWide: true})], ...type}) => makeType({
	files: [`data/${type.prop}s.json`],
	sections: [section("Basics", [nameField, ...fields]), section("Description", txt), ...more, loreSection],
	template: {entries: [`Describe the ${type.label.toLowerCase()}.`]},
	...type,
});

/** The value of a code, for the small text in the list. */
const labelOf = (options, val) => options.find(([it]) => it === val)?.[1] ?? "";

// ----- Characters -----

const spellSection = () => section("Spells", [grantedSpells()], {isFolded: true, hint: "Describe them in the text too."});
const getPointers = ent => [...grantPointers(ent), ...pickPointers(ent), ...grantedSpellPointers(ent)];

const FEAT_CATEGORIES = [[null, "None (2014 rules)"], ["O", "Origin"], ["G", "General"], ["FS", "Fighting style"], ["FS:P", "Fighting style replacement (paladin)"], ["FS:R", "Fighting style replacement (ranger)"], ["EB", "Epic boon"], ["D", "Dragonmark"], ["DG", "Dark gift"]];

/** [{"level": 4, "other": "The ability to cast at least one spell"}] */
const prerequisite = group("prerequisite", "Prerequisite", [
	part("level", "From level", integer, {isShort: true, placeholder: "Any"}),
	part("other", "Needs", text, {isGrow: true, placeholder: "e.g. Strength 13 or higher"}),
], {
	isWide: true,
	read: ({prerequisite: val}) => {
		if (val == null) return {level: "", other: ""};
		const {level = null, other = "", ...rest} = Array.isArray(val) && val.length === 1 && isObject(val[0]) ? val[0] : {rest: true};
		return Object.keys(rest).length || !(level === null || Number.isInteger(level)) || typeof other !== "string" ? CUSTOM : {level: level === null ? "" : String(level), other};
	},
	write: (out, val) => {
		const all = {};
		setKey(all, "level", parseNumber(val.level, "From level", {isInteger: true}));
		setKey(all, "other", val.other.trim());
		setKey(out, "prerequisite", Object.keys(all).length ? [all] : null);
	},
});

export const feat = simple({
	prop: "feat",
	label: "Feat",
	plural: "Feats",
	fields: [field("category", "Category", choice(FEAT_CATEGORIES)), prerequisite, flag("repeatable", "Can be taken more than once")],
	more: [
		section("What it gives", [abilityBonuses(), skills(), languages(), tools(), weapons(), armors(), damageList("resist", "Resistances"), otherSenses(), picks()], {isFolded: true, hint: FILTER_HINT}),
		spellSection(),
		effectsSection(),
	],
	pointers: getPointers,
	info: ent => labelOf(FEAT_CATEGORIES.slice(1), ent.category),
});

export const background = simple({
	prop: "background",
	label: "Background",
	plural: "Backgrounds",
	blockTypes: ["background"],
	text: [introField("Description", {isWide: true, hint: "\"- **Languages:** Two of your choice\" makes a list like that of the official backgrounds."}), namedBlocks("Features", "feature", {isWide: true})],
	more: [section("What it gives", [skills(), languages(), tools(), abilityBonuses(), picks()], {isFolded: true, hint: FILTER_HINT}), spellSection()],
	pointers: getPointers,
	template: {
		skillProficiencies: [{insight: true, religion: true}],
		entries: [
			{type: "list",
				style: "list-hang-notitle",
				items: [
					{type: "item", name: "Skill Proficiencies:", entry: "{@skill Insight}, {@skill Religion}"},
					{type: "item", name: "Languages:", entry: "Two of your choice"},
					{type: "item", name: "Equipment:", entry: "A set of {@item common clothes|phb} and a {@item pouch|phb} containing 10 gp"},
				]},
			{type: "entries", name: "Feature: New Feature", entries: ["Describe the feature."]},
		],
	},
});

const FEATURE_TYPES = [
	["EI", "Eldritch invocation"], ["MM", "Metamagic"], ["MV:B", "Battle master maneuver"], ["AI", "Artificer infusion"], ["AS", "Arcane shot"], ["ED", "Elemental discipline"], ["PB", "Pact boon"], ["RN", "Rune knight rune"],
	["FS:F", "Fighting style (fighter)"], ["FS:P", "Fighting style (paladin)"], ["FS:R", "Fighting style (ranger)"], ["FS:B", "Fighting style (bard)"], ["RP", "Renown perk"], ["OTH", "Other"],
];
export const optionalFeature = simple({
	prop: "optionalfeature",
	label: "Optional feature",
	plural: "Optional features",
	fields: [field("featureType", "Kind", list(FEATURE_TYPES), {isWide: true}), prerequisite],
	more: [section("What it gives", [picks()], {isFolded: true, hint: FILTER_HINT}), spellSection(), effectsSection()],
	pointers: getPointers,
	filters: [filter("Kind", ent => ent.featureType, FEATURE_TYPES)],
	isLike: ent => !!ent.featureType,
	template: {featureType: ["OTH"], entries: ["Describe the feature."]},
	info: ent => labelOf(FEATURE_TYPES, ent.featureType?.[0]),
});

export const reward = simple({
	prop: "reward",
	label: "Supernatural gift",
	plural: "Supernatural gifts",
	fields: [field("type", "Kind", combo(same(["Blessing", "Boon", "Charm", "Curse", "Draconic Gift", "Piety Trait", "Other"])))],
	template: {type: "Blessing", entries: ["Describe the gift."]},
	info: ent => ent.type ?? "",
});

// ----- The world -----

const DOMAINS = ["Arcana", "Death", "Forge", "Grave", "Knowledge", "Life", "Light", "Nature", "Order", "Peace", "Tempest", "Trickery", "Twilight", "War"];
export const deity = simple({
	prop: "deity",
	label: "Deity",
	plural: "Deities",
	files: ["data/deities.json"],
	canLink: false,
	scope: ["pantheon"],
	hideKeys: ["pantheon"],
	infoLabel: "Pantheon",
	isLike: ent => !!ent.pantheon,
	fields: [
		field("pantheon", "Pantheon", text),
		field("title", "Title", text, {hint: "God of storms"}),
		field("alignment", "Alignment", combo(ALIGNMENTS, {isStrict: true})),
		field("domains", "Domains", list(DOMAINS), {used: ent => ent.domains, isWide: true}),
		field("province", "Province", text, {hint: "Oceans and storms"}),
		field("symbol", "Symbol", text),
		field("altNames", "Other names", list(), {isWide: true, placeholder: "Type a name"}),
	],
	template: {pantheon: "Faleria", alignment: ["N"], domains: ["Knowledge"], entries: ["Describe the deity."]},
	info: ent => ent.pantheon ?? "",
});

const LANGUAGE_TYPES = [[null, "None"], ["standard", "Standard"], ["exotic", "Exotic"], ["rare", "Rare"], ["secret", "Secret"]];
export const language = simple({
	prop: "language",
	label: "Language",
	plural: "Languages",
	fields: [
		field("type", "Kind", choice(LANGUAGE_TYPES)),
		field("script", "Script", combo(same(["Celestial", "Common", "Draconic", "Dwarvish", "Elvish", "Infernal"]))),
		field("origin", "Origin", text),
		field("typicalSpeakers", "Spoken by", list(), {isWide: true, placeholder: "Type who speaks it"}),
	],
	isLike: ent => !!ent.typicalSpeakers,
	template: {type: "standard", typicalSpeakers: ["Humans"], script: "Common", entries: ["Describe the language."]},
	info: ent => ent.type ?? "",
});

// ----- Dangers and objects -----

const TRAPS = [["TRP", "Trap"], ["MECH", "Mechanical trap"], ["MAG", "Magical trap"], ["SMPL", "Simple trap"], ["CMPX", "Complex trap"], ["HAUNT", "Haunted trap"]];
export const trap = simple({
	prop: "trap",
	label: "Trap",
	plural: "Traps",
	files: ["data/trapshazards.json"],
	fields: [field("trapHazType", "Kind", choice(TRAPS))],
	isLike: ent => TRAPS.some(([it]) => it === ent.trapHazType),
	template: {trapHazType: "MECH", entries: ["Describe the trap."]},
	info: ent => labelOf(TRAPS, ent.trapHazType),
});

const HAZARDS = [[null, "Hazard"], ["ENV", "Environmental hazard"], ["WLD", "Wilderness hazard"], ["WTH", "Weather"], ["EST", "Eldritch storm"], ["GEN", "Generic"]];
export const hazard = simple({
	prop: "hazard",
	label: "Hazard",
	plural: "Hazards",
	files: ["data/trapshazards.json"],
	fields: [field("trapHazType", "Kind", choice(HAZARDS))],
	isLike: ent => !!ent.trapHazType,
	template: {trapHazType: "ENV", entries: ["Describe the hazard."]},
	info: ent => labelOf(HAZARDS.slice(1), ent.trapHazType),
});

const OBJECT_TYPES = [["GEN", "Generic"], ["SW", "Siege weapon"], ["U", "Unknown"]];
/** Its AC and hit points: a number, or a text for one that depends on something. */
const numberOrText = (id, label) => field(id, label, {
	widget: "text",
	blank: "",
	read: val => val == null ? "" : Number.isInteger(val) ? String(val) : isObject(val) && Object.keys(val).length === 1 && typeof val.special === "string" ? val.special : CUSTOM,
	write: txt => /^\d+$/.test(txt.trim()) ? Number(txt) : txt.trim() ? {special: txt.trim()} : undefined,
});
export const object = simple({
	prop: "object",
	label: "Object",
	plural: "Objects",
	fields: [
		field("objectType", "Kind", choice(OBJECT_TYPES)),
		field("size", "Size", choice([...SIZES, [["V"], "Varies"]])),
		numberOrText("ac", "Armor Class"),
		numberOrText("hp", "Hit Points"),
	],
	more: [section("Defenses", [damageList("resist", "Resistances"), damageList("immune", "Immunities"), damageList("vulnerable", "Vulnerabilities"), conditionList("conditionImmune", "Condition immunities")])],
	infoLabel: "Kind",
	info: ent => labelOf(OBJECT_TYPES, ent.objectType),
	isLike: ent => !!ent.objectType,
	template: {size: ["M"], objectType: "GEN", ac: 15, hp: 20, immune: ["poison", "psychic"], entries: ["Describe the object."]},
});

// ----- Rules -----

const RULE_TYPES = [[null, "None"], ["C", "Core"], ["O", "Optional"], ["V", "Variant"], ["VO", "Variant, optional"]];
export const rule = simple({prop: "variantrule", label: "Rule", plural: "Rules", fields: [field("ruleType", "Kind", choice(RULE_TYPES))], info: ent => labelOf(RULE_TYPES.slice(1), ent.ruleType)});

const UNITS = [["action", "Action"], ["bonus", "Bonus action"], ["reaction", "Reaction"], ["free", "Free"]];
export const action = simple({
	prop: "action",
	label: "Action",
	plural: "Actions",
	fields: [field("time", "Takes", combo(UNITS.map(([unit, label]) => [unit === "free" ? ["Free"] : [{number: 1, unit}], label]), {
		toText: val => Array.isArray(val) && val.length === 1 && typeof val[0] === "string" ? val[0] : null,
		fromText: txt => [txt],
	}))],
	template: {time: [{number: 1, unit: "action"}], entries: ["Describe the action."]},
});

export const skill = simple({
	prop: "skill",
	label: "Skill",
	plural: "Skills",
	fields: [field("ability", "Ability", choice(ABILITY_NAMES))],
	template: {ability: "int", entries: ["Describe the skill."]},
	infoLabel: "Ability",
	info: ent => labelOf(ABILITY_NAMES, ent.ability),
});

export const sense = simple({prop: "sense", label: "Sense", plural: "Senses"});

const CONDITION_FILES = {files: ["data/conditionsdiseases.json"]};
export const condition = simple({prop: "condition", label: "Condition", plural: "Conditions", ...CONDITION_FILES});
export const status = simple({prop: "status", label: "Status", plural: "Statuses", ...CONDITION_FILES});
export const disease = simple({prop: "disease", label: "Disease", plural: "Diseases", ...CONDITION_FILES, fields: [field("type", "Kind", combo(same(["Magical Contagion"])))]});
