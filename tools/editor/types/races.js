import {CUSTOM, choice, combo, field, group, integer, isObject, list, part, reference, setKey, text} from "../fields.js";
import {CREATURE_TYPES, SIZES} from "./options.js";
import {abilityBonuses, armors, grantPointers, languages, skills, speeds, statBonuses, tools, weapons} from "./grants.js";
import {grantedSpellPointers, grantedSpells} from "./granted-spells.js";
import {otherSenses, pickPointers, picks} from "./picks.js";
import {effectsSection} from "./effects.js";
import {conditionList, damageList, introField, loreSection, makeType, nameField, namedBlocks, section} from "./base.js";

const FILES = ["data/races.json"];

const RACE_SIZES = [...SIZES, [["V"], "Varies"]];

/** How old they get: {"mature": 18, "max": 80}. */
const age = group("age", "Age in years", [
	part("mature", "Grown up at", integer, {isShort: true}),
	part("max", "Lives to about", integer, {isShort: true}),
], {
	read: ({age: val}) => {
		if (val == null) return {mature: "", max: ""};
		return isObject(val) && Object.entries(val).every(([k, v]) => ["mature", "max"].includes(k) && Number.isInteger(v)) ? {mature: String(val.mature ?? ""), max: String(val.max ?? "")} : CUSTOM;
	},
	write: (out, val) => {
		const all = {};
		for (const [k, label] of [["mature", "Grown up at"], ["max", "Lives to about"]]) setKey(all, k, integer.write(val[k], label));
		setKey(out, "age", all);
	},
});

/** Random height and weight, as {"baseHeight": 56, "heightMod": "2d10", "baseWeight": 110, "weightMod": "2d4"} in inches and pounds. */
const SIZE_PARTS = [["baseHeight", "Height in inches", integer, "56"], ["heightMod", "Plus a roll of", text, "2d10"], ["baseWeight", "Weight in lb.", integer, "110"], ["weightMod", "Plus the height roll times", text, "2d4"]];
const heightAndWeight = group("heightAndWeight", "Height and weight", SIZE_PARTS.map(([id, label, codec, placeholder]) => part(id, label, codec, {placeholder})), {
	isWide: true,
	read: ({heightAndWeight}) => {
		const val = heightAndWeight ?? {};
		if (!isObject(val) || !Object.keys(val).every(k => SIZE_PARTS.some(([id]) => id === k))) return CUSTOM;
		const out = Object.fromEntries(SIZE_PARTS.map(([id,, codec]) => [id, codec.read(val[id])]));
		return Object.values(out).includes(CUSTOM) ? CUSTOM : out;
	},
	write: (out, val) => {
		const all = {};
		for (const [id, label, codec] of SIZE_PARTS) setKey(all, id, codec.write(val[id], label));
		setKey(out, "heightAndWeight", all);
	},
});

const DISTANCES = [[60, "60 ft."], [120, "120 ft."]];
const distance = (id, label) => field(id, label, combo(DISTANCES, {
	toText: val => Number.isInteger(val) ? `${val} ft.` : null,
	fromText: txt => integer.write(txt.replace(/\s*(ft\.?|feet)$/i, ""), label),
}), {placeholder: "None"});

/** What a race and a subrace both have. */
const traits = [
	introField("Description", {isWide: true}),
	namedBlocks("Traits", "trait", {isWide: true}),
];
const gives = [
	skills(),
	languages(),
	tools(),
	weapons(),
	armors(),
	picks(),
];
const getPointers = ent => [...grantPointers(ent), ...pickPointers(ent), ...grantedSpellPointers(ent)];
const defenses = [
	distance("darkvision", "Darkvision"),
	distance("blindsight", "Blindsight"),
	otherSenses(),
	damageList("resist", "Resistances"),
	damageList("immune", "Immunities"),
	damageList("vulnerable", "Vulnerabilities"),
	conditionList("conditionImmune", "Condition immunities"),
];
const TEXT_HINT = "The site doesn't add these to the text by itself: it only shows the ability scores, creature type, size and speed. The rest is for its search filters, so describe it as traits too.";
const SPELL_HINT = "Describe them as a trait too: the site doesn't add them to the text.";
const body = section("Body", [age, heightAndWeight], {isFolded: true});

export const race = makeType({
	prop: "race",
	label: "Race",
	plural: "Races",
	files: FILES,
	blockTypes: ["race", "subrace"],
	sections: [
		section("Basics", [
			nameField,
			field("size", "Size", choice(RACE_SIZES)),
			field("creatureTypes", "Creature type", list(CREATURE_TYPES), {symbols: "creature", placeholder: "Humanoid"}),
			speeds(),
			abilityBonuses(),
			statBonuses(),
		]),
		section("Description and traits", traits),
		section("Proficiencies and languages", gives, {isFolded: true, hint: TEXT_HINT}),
		section("Senses and defenses", defenses, {isFolded: true, hint: TEXT_HINT}),
		section("Spells", [grantedSpells({hint: "Those of a subrace take the place of its race's."})], {isFolded: true, hint: SPELL_HINT}),
		body,
		effectsSection(),
		loreSection,
	],
	template: {size: ["M"], speed: 30, entries: ["Describe the race."]},
	infoLabel: "Size",
	followers: "subrace",
	pointers: getPointers,
	info: ent => (ent.size ?? []).length === 1 ? RACE_SIZES.find(([[it]]) => it === ent.size[0])?.[1] ?? "" : "",
});

/** Some official subraces have no name: they only change their race. */
export const subrace = makeType({
	prop: "subrace",
	label: "Subrace",
	plural: "Subraces",
	files: FILES,
	canLink: false,
	fluffProp: "race",
	getFluffName: ent => ent.name ? `${ent.raceName} (${ent.name})` : ent.raceName,
	blockTypes: ["subrace", "race"],
	scope: ["raceName", "raceSource"],
	isLike: ent => !!(ent.raceName && ent.raceSource),
	/** The site lists it as a race: "Elf (High)", or "Dragonborn (Chromatic; Black)" if its race has such a name already. */
	hideCategories: [],
	toHideRow: ({name, raceName = ""}, source) => {
		const [, start, kind] = /^(.*?)\((.*?)\)$/.exec(raceName) ?? [];
		return {category: "race", source, name: !name ? raceName : kind ? `${start}(${kind}; ${name})` : `${raceName} (${name})`};
	},
	sections: [
		section("Basics", [
			nameField,
			reference("race", "Race", "race", ["raceName", "raceSource"], {
				pNote: async ({name: own, race: {name, source}}, database) => {
					if (!name) return "";
					return await database.pFind("race", name, source) ? `On the site: ${name} (${own || "..."}). It has everything the race has, plus what you fill in here.` : `There is no race "${name}" (${source}).`;
				},
			}),
			speeds(),
			abilityBonuses(),
			statBonuses(),
		]),
		section("Description and traits", traits),
		section("Proficiencies and languages", gives, {isFolded: true, hint: TEXT_HINT}),
		section("Senses and defenses", defenses, {isFolded: true, hint: TEXT_HINT}),
		section("Spells", [grantedSpells({hint: "They take the place of the race's, so add those too."})], {isFolded: true, hint: SPELL_HINT}),
		body,
		effectsSection(),
		loreSection,
	],
	template: async (book, database) => {
		const own = database.getOwnRows().filter(it => it.type.prop === "race");
		const parent = (own.find(it => it.book === book) ?? own[0])?.ent ?? await database.pFind("race", "Elf", "PHB");
		return {
			...(parent ? {raceName: parent.name, raceSource: parent.source} : {}),
			entries: [{type: "entries", name: "New trait", entries: ["Describe the trait."]}],
		};
	},
	/** The site shows it as a race, with everything of the race it belongs to. */
	pGetPreview: async (ent, database) => {
		const parent = ent.raceName && await database.pFind("race", ent.raceName, ent.raceSource);
		return {...(parent ? await database.pResolve("race", parent) : {name: ent.raceName ?? "?", source: ent.source, entries: []}), subraces: [ent]};
	},
	displayName: ent => ent.name || `${ent.raceName ?? ""} (no name)`.trim(),
	infoLabel: "Race",
	info: ent => ent.raceName ?? "",
	pointers: ent => [
		...(ent.raceName ? [{prop: "race", name: ent.raceName, source: ent.raceSource, move: (raceName, raceSource) => Object.assign(ent, {raceName, raceSource})}] : []),
		...getPointers(ent),
	],
});
