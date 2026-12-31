import {CUSTOM, FormError, blocks, choice, clone, field, group, isObject, isSame, list, part, reference, setKey, text} from "../fields.js";
import {CLASS_PARTS, SUBCLASS_PARTS, getSubclassLevels} from "./features.js";
import {ABILITY_NAMES, ARMORS, TOOLS, WEAPONS, titled} from "./options.js";
import {loreSection, makeType, nameField, ownArmorCategories, ownTools, ownWeapons, section, toOwn} from "./base.js";
import {skillChoices} from "./grants.js";
import {grantedSpellPointers, grantedSpells} from "./granted-spells.js";
import {pickPointers, picks} from "./picks.js";
import {ARMOR_CATEGORIES, TOOL_CHOICES} from "../../../characters/model/item-kinds.js";

const INDEX = "data/class/index.json";
const nameOfUid = uid => titled([uid.split("|")[0]])[0][1];

// ----- Spellcasting -----

const PROGRESSIONS = [[null, "Doesn't cast spells"], ["full", "Full, like a wizard"], ["1/2", "Half, like a paladin"], ["1/3", "A third, like an eldritch knight"], ["pact", "Pact magic, like a warlock"], ["artificer", "Half from level 1, like an artificer"]];

// The spell slots of a full caster by level
const SLOTS = [
	[2], [3], [4, 2], [4, 3], [4, 3, 2], [4, 3, 3], [4, 3, 3, 1], [4, 3, 3, 2], [4, 3, 3, 3, 1], [4, 3, 3, 3, 2], [4, 3, 3, 3, 2, 1], [4, 3, 3, 3, 2, 1], [4, 3, 3, 3, 2, 1, 1], [4, 3, 3, 3, 2, 1, 1],
	[4, 3, 3, 3, 2, 1, 1, 1], [4, 3, 3, 3, 2, 1, 1, 1], [4, 3, 3, 3, 2, 1, 1, 1, 1], [4, 3, 3, 3, 3, 1, 1, 1, 1], [4, 3, 3, 3, 3, 2, 1, 1, 1], [4, 3, 3, 3, 3, 2, 2, 1, 1],
];
const ORDINALS = ["1st", "2nd", "3rd", "4th", "5th", "6th", "7th", "8th", "9th"];
const FULL_LEVEL = {
	"full": level => level,
	"1/2": level => level < 2 ? 0 : Math.ceil(level / 2),
	"1/3": level => level < 3 ? 0 : Math.ceil(level / 3),
	"artificer": level => Math.ceil(level / 2),
};

/** The columns of the class table that show its spell slots. */
function makeSlotTable (progression) {
	const levels = Array.from({length: 20}, (_, i) => i + 1);
	if (progression === "pact") {
		return {
			colLabels: ["Spell Slots", "Slot Level"],
			rows: levels.map(it => [it < 2 ? 1 : it < 11 ? 2 : it < 17 ? 3 : 4, ORDINALS[Math.min(Math.ceil(it / 2), 5) - 1]]),
		};
	}
	const rows = levels.map(it => SLOTS[FULL_LEVEL[progression](it) - 1] ?? []);
	const width = rows.at(-1).length;
	return {title: "Spell Slots per Spell Level", colLabels: ORDINALS.slice(0, width), rowsSpellProgression: rows.map(it => Array.from({length: width}, (_, i) => it[i] ?? 0))};
}
const isSlotTable = it => !!it.rowsSpellProgression || !!it.colLabels?.includes("Slot Level");

/** `tables` is the key with the extra columns of the class table. */
const casting = tables => group("casting", "Spellcasting", [
	part("progression", "Spellcasting", choice(PROGRESSIONS), {isGrow: true}),
	part("ability", "Spellcasting ability", choice([[null, "None"], ...ABILITY_NAMES]), {isGrow: true}),
	{id: "slots", label: "Show the spell slots in the class table", widget: "check", blank: false, isShown: ({progression}) => !!progression},
], {
	isWide: true,
	keys: ["casterProgression", "spellcastingAbility", tables],
	read: ent => {
		const [progression, ability] = [ent.casterProgression ?? null, ent.spellcastingAbility ?? null];
		return PROGRESSIONS.some(([it]) => it === progression) && (ability === null || ABILITY_NAMES.some(([it]) => it === ability)) ? {progression, ability, slots: !!ent[tables]?.some(isSlotTable)} : CUSTOM;
	},
	write: (out, {progression, ability, slots}, orig) => {
		setKey(out, "casterProgression", progression);
		setKey(out, "spellcastingAbility", ability);
		const old = orig[tables] ?? [];
		const hasSlots = slots && !!progression;
		if (hasSlots === old.some(isSlotTable) && (!hasSlots || progression === orig.casterProgression)) return;
		if (old.some(it => isSlotTable(it) && !it.rowsSpellProgression && it.colLabels.length > 2)) throw new FormError("Spellcasting: the class table has the spell slots next to other columns. Change it in the JSON.");
		setKey(out, tables, [...old.filter(it => !isSlotTable(it)), ...(hasSlots ? [makeSlotTable(progression)] : [])]);
	},
});

/** The spells it can choose from, one by one or as all of another class's list. Only custom classes say so themselves. */
const spellList = id => field(id, "Spell list", list(["Bard", "Cleric", "Druid", "Paladin", "Ranger", "Sorcerer", "Warlock", "Wizard"].flatMap(className => [["PHB", ""], ["XPHB", " (2024)"]].map(([classSource, suffix]) => [{className, classSource}, `Every ${className.toLowerCase()} spell${suffix}`])), {mustPick: "Add spells with \"Pick spells...\"."}), {
	isWide: true,
	browse: {label: "Pick spells...", title: "Add spells to the list", types: ["spell"], toValue: ({ent, source}) => `${ent.name}|${source}`.toLowerCase()},
	describe: val => isObject(val) ? val.className ? `Every ${val.className.toLowerCase()} spell (${val.classSource ?? "PHB"})` : "Custom" : `${nameOfUid(val)} (${(val.split("|")[1] ?? "PHB").toUpperCase()})`,
});

/** What a spell list refers to, see base.js. */
const getSpellPointers = (spells = []) => spells.map((it, i) => {
	if (isObject(it)) return {prop: "class", name: it.className, source: it.classSource, move: (className, classSource) => { spells[i] = {...it, className, classSource}; }};
	const [name, source] = it.split("|");
	return {prop: "spell", name, source, move: (...to) => { spells[i] = to.join("|").toLowerCase(); }};
});

/** The weapons and tools of custom books in its proficiencies: "{@item bear claw|FBG|bear claws}" */
const getItemPointers = ({startingProficiencies: all}) => ["weapons", "tools"].flatMap(key => (all?.[key] ?? []).flatMap((it, i) => {
	const [, name, source, shown] = typeof it === "string" ? /^\{@item ([^|}]+)\|([^|}]+)(?:\|([^|}]+))?\}$/.exec(it) ?? [] : [];
	const move = (newName, newSource) => { all[key][i] = `{@item ${newName.toLowerCase()}|${newSource}${shown ? `|${newName.toLowerCase()}s` : ""}}`; };
	return name ? ["item", "baseitem"].map(prop => ({prop, name, source, move})) : [];
}));

// ----- Proficiencies -----

/** One of the lists in "startingProficiencies". For their search filters, official classes repeat some in another format. */
const proficiency = (id, label, options, repeated, moreOptions) => field(id, label, list(options), {
	moreOptions,
	isWide: true,
	keys: ["startingProficiencies"],
	describe: val => isObject(val) ? `${val.full ?? val.proficiency}${val.optional ? " (optional)" : ""}` : null,
	read: ({startingProficiencies: val}) => val?.[id] == null ? [] : Array.isArray(val[id]) ? clone(val[id]) : CUSTOM,
	write: (out, val, {startingProficiencies: orig}) => {
		const all = {...out.startingProficiencies};
		setKey(all, id, clone(val));
		if (!isSame(all[id], orig?.[id])) delete all[repeated];
		setKey(out, "startingProficiencies", all);
	},
});

// These lists hold what the site shows: a text, which can have links
const isOwnCategory = name => !ARMORS.some(([it]) => it === name) || ARMOR_CATEGORIES.some(([it]) => it === name);
const CLASS_ARMORS = ARMORS.map(([it, label]) => isOwnCategory(it) ? [`${it} armor`, label] : [it, label]);
const ownClassArmors = database => ownArmorCategories(database).map(([it, label]) => [`${it} armor`, `${label} armor`]).filter(([it]) => !CLASS_ARMORS.some(([known]) => known === it));
const toLink = isMany => ({source}, name) => `{@item ${name.toLowerCase()}|${source}${isMany ? `|${name.toLowerCase()}s` : ""}}`;
const TOOL_OPTIONS = TOOL_CHOICES.map(([it]) => [it, it.replace(/\{@item ([^|}]*)(?:\|[^|}]*)?(?:\|([^|}]*))?\}/g, (_, name, shown) => shown ?? name).replace(/^./, it => it.toUpperCase())]);

const saves = {
	...field("proficiency", "Saving throws", {widget: "checks", options: ABILITY_NAMES, blank: []}),
	isWide: true,
	read: ({proficiency: val}) => val == null ? [] : Array.isArray(val) && val.every(it => ABILITY_NAMES.some(([ab]) => ab === it)) ? clone(val) : CUSTOM,
	write: (out, val) => setKey(out, "proficiency", clone(val)),
};

// ----- Features -----

const MAX_LEVEL = 20;

/** The features by level. `refs` is where the stored entry lists them: one that uses those of another class has nothing to edit. */
const features = (parts, refs, opts) => blocks("_features", "Features", {
	isWide: true,
	isLabelled: false,
	hasLevel: true,
	keys: ["_features", refs],
	newBlock: values => ({name: "New feature", level: values._features.at(-1)?.level ?? 1, entries: ["Describe the feature."]}),
	toInsert: ({name, level, entries}, source) => parts.toOwn([{name, level, entries}], source)[0],
	read: ent => Array.isArray(ent._features) ? clone(ent._features) : ent[refs]?.length ? CUSTOM : [],
	write: (out, val, orig) => {
		if (!val.length && !orig._features) return;
		for (const it of val) {
			if (!String(it.name ?? "").trim()) throw new FormError("Every feature needs a name.");
			if (!(Number.isInteger(it.level) && it.level >= 1 && it.level <= MAX_LEVEL)) throw new FormError(`Feature "${it.name}": the level must be a whole number from 1 to ${MAX_LEVEL}.`);
		}
		out._features = clone(val);
	},
	...opts,
});

/** An entry with its features, as one of the book `source`. */
const toOwnWith = parts => (ent, source) => ({...toOwn(ent, source), ...(ent._features ? {_features: parts.toOwn(ent._features, source)} : {})});

// ----- The types -----

const givenSpells = () => section("Spells it gives", [grantedSpells({hint: "They don't count towards the spells that the character knows or prepares."})], {isFolded: true, hint: "Such as a domain's spells. Describe them in a feature too."});

const HIT_DICE = [[null, "None"], ...[6, 8, 10, 12].map(faces => [{number: 1, faces}, `d${faces}`])];
const castsSpells = ent => !!(ent.casterProgression || ent.spellcastingAbility);

export const cls = makeType({
	prop: "class",
	label: "Class",
	plural: "Classes",
	index: INDEX,
	parts: CLASS_PARTS,
	blockTypes: ["class", "subclass"],
	sections: [
		section("Basics", [
			nameField,
			field("hd", "Hit die", choice(HIT_DICE)),
			field("subclassTitle", "What it calls its subclasses", text, {hint: "Martial Archetype"}),
			saves,
		]),
		section("Proficiencies", [
			proficiency("armor", "Armor", CLASS_ARMORS, "armorProficiencies", ownClassArmors),
			proficiency("weapons", "Weapons", WEAPONS.map(([it, label]) => [it.includes("|") ? `{@item ${it}|${it.split("|")[0]}s}` : it, label]), "weaponProficiencies", ownWeapons(toLink(true))),
			proficiency("tools", "Tools", [...TOOLS, ...TOOL_OPTIONS], "toolProficiencies", ownTools(toLink(false))),
			skillChoices("skills", {
				isFixed: false,
				keys: ["startingProficiencies"],
				read: ent => ent.startingProficiencies?.skills,
				store: (out, val) => {
					const all = {...out.startingProficiencies};
					setKey(all, "skills", val);
					setKey(out, "startingProficiencies", all);
				},
			}),
		]),
		section("What players can pick", [picks()], {isFolded: true, hint: "Only for characters that start in this class, next to the proficiencies above."}),
		section("Spellcasting", [casting("classTableGroups"), spellList("classSpells")]),
		givenSpells(),
		section("Features", [features(CLASS_PARTS, "classFeatures", {gainLabel: "Players choose their subclass, or get its next feature, at this level"})], {
			hint: "Mark the levels at which players get something from their subclass.",
		}),
		loreSection,
	],
	template: {
		hd: {number: 1, faces: 8},
		proficiency: ["str", "con"],
		startingProficiencies: {armor: ["light"], weapons: ["simple"], skills: [{choose: {from: ["athletics", "history", "insight", "survival"], count: 2}}]},
		subclassTitle: "Path",
		_features: [
			{name: "First Feature", level: 1, entries: ["Describe the feature."]},
			{name: "Path", level: 3, entries: ["At 3rd level, you choose a path. Your choice grants you features at 3rd level and again later."], _gainSubclassFeature: true},
		],
	},
	infoLabel: "Hit die",
	info: ent => ent.hd?.faces ? `d${ent.hd.faces}` : "",
	isLike: ent => !!(ent.hd || ent.classFeatures),
	pointers: ent => [...getSpellPointers(ent.classSpells), ...getItemPointers(ent), ...pickPointers(ent), ...grantedSpellPointers(ent)],
	toOwn: toOwnWith(CLASS_PARTS),
	/** The site keeps the spell lists of the official classes with the spells, by the name of the class. */
	pComplete: async ent => {
		if (castsSpells(ent) && !ent.classSpells) ent.classSpells = [{className: ent.name, classSource: ent.source}];
	},
});

const describeLevels = levels => levels.length > 1 ? `levels ${levels.slice(0, -1).join(", ")} and ${levels.at(-1)}` : `level ${levels[0]}`;

/** The class that a new subclass belongs to: the book's own first, then one of another custom book. */
async function pGetClass (book, database) {
	const own = database.getOwnRows().filter(it => it.type.prop === "class");
	const row = own.find(it => it.book === book) ?? own[0];
	return row?.ent ?? database.pFind("class", "Fighter", "PHB");
}

export const subclass = makeType({
	prop: "subclass",
	label: "Subclass",
	plural: "Subclasses",
	index: INDEX,
	canLink: false,
	parts: SUBCLASS_PARTS,
	blockTypes: ["subclass", "class"],
	uniqueKeys: {name: "name", shortName: "short name"},
	scope: ["className", "classSource"],
	hideKeys: ["className", "classSource", "shortName"],
	isLike: ent => !!(ent.className && ent.shortName),
	sections: [
		section("Basics", [
			{
				...nameField,
				write: (out, val, orig) => {
					nameField.write(out, val, orig);
					if (orig.shortName == null || orig.shortName === orig.name) out.shortName = out.name;
				},
			},
			reference("class", "Class", "class", ["className", "classSource"], {
				/** When the class gives subclass features, which is when the site shows them. */
				pNote: async ({class: {name, source}}, database) => {
					const found = name && await database.pFind("class", name, source);
					if (!found) return name ? `There is no class "${name}" (${source}).` : "";
					const levels = getSubclassLevels(found);
					return levels.length ? `Gives subclass features at ${describeLevels(levels)}. Features at other levels aren't shown on the site.` : `${name} doesn't give subclass features yet: open it, and mark the levels under "Features".`;
				},
			}),
			field("shortName", "Short name", text, {
				placeholder: "The same as the name",
				hint: "Lore for College of Lore",
				read: ({name, shortName}) => shortName == null || shortName === name ? "" : shortName,
				write: (out, val) => { out.shortName = val.trim() || out.name; },
			}),
		]),
		section("Features", [features(SUBCLASS_PARTS, "subclassFeatures", {
			newBlock: values => ({name: "New feature", level: values._features.at(-1)?.level ?? 3, entries: ["Describe the feature."]}),
		})]),
		section("Spellcasting", [casting("subclassTableGroups"), {...spellList("subclassSpells"), label: "Extra spells on its spell list"}], {isFolded: true, hint: "Only for a subclass that casts spells when its class doesn't, or that adds to its class's list."}),
		givenSpells(),
		section("What players can pick", [picks()], {isFolded: true, hint: "Describe it in a feature too."}),
		loreSection,
	],
	template: async (book, database) => {
		const parent = await pGetClass(book, database);
		return {
			shortName: "New subclass",
			...(parent ? {className: parent.name, classSource: parent.source} : {}),
			_features: [{name: "New Feature", level: (parent && getSubclassLevels(parent)[0]) || 3, entries: ["Describe the subclass and what it gives at this level."]}],
		};
	},
	infoLabel: "Class",
	/** Many 2014 subclasses come in two versions, one for each edition of their class. */
	info: ent => `${ent.className ?? ""}${ent.classSource === "XPHB" ? " (2024)" : ""}`,
	pointers: ent => [
		...(ent.className ? [{
			prop: "class",
			name: ent.className,
			source: ent.classSource,
			move: (className, classSource) => Object.assign(ent, {className, classSource}), // its features follow when they are stored
		}] : []),
		...getSpellPointers(ent.subclassSpells),
		...pickPointers(ent),
		...grantedSpellPointers(ent),
	],
	toOwn: toOwnWith(SUBCLASS_PARTS),
});
