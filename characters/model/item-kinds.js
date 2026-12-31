/**
 * What Faleria adds to weapons, armor and tools, for the editor and the character app. An item of a custom book has it in `foundryFlags.faleria`:
 *   damageTypes    what else a weapon can deal instead of its `dmgType`, for the player to choose with each attack: ["B"]
 *   armorCategory  "woven", "mail", "plated", or one that the writer made up. It stands next to light, medium and heavy, which decide about Dexterity
 *   toolCategory   "crafting", "harvesting" or "activity"
 * The site shows them with `js/faleria.js`, which can't load modules: it has a list of the official tools of its own (`tools/tests/faleria.test.mjs` compares them).
 */

export const ARMOR_CATEGORIES = [["woven", "Woven"], ["mail", "Mail"], ["plated", "Plated"]];
export const TOOL_CATEGORIES = [["crafting", "Crafting"], ["harvesting", "Harvesting"], ["activity", "Activity"]];
/** "anyCraftingTool", for a tool of choice from a category. The books' own keys look the same. */
export const anyToolKey = category => `any${category[0].toUpperCase()}${category.slice(1)}Tool`;

/**
 * The proficiencies of a class with tools of the player's choice, as [text, given]: the site shows the text, and the character app asks for what is given.
 * An official class has both; one of a custom book only the text.
 */
const NUMBERS = ["one", "two", "three"];
export const TOOL_CHOICES = [
	["one type of {@item artisan's tools|PHB} of your choice", {anyArtisansTool: 1}],
	["one {@item musical instrument|PHB} of your choice", {anyMusicalInstrument: 1}],
	["three {@item musical instrument|PHB|musical instruments} of your choice", {anyMusicalInstrument: 3}],
	["one type of {@item gaming set|PHB} of your choice", {anyGamingSet: 1}],
	...["", ...TOOL_CATEGORIES.map(([id]) => `${id} `)].flatMap(category => NUMBERS.map((num, i) => [`${num} ${category}tool${i ? "s" : ""} of your choice`, {[category ? anyToolKey(category.trim()) : "anyTool"]: i + 1}])),
];

/** Where the official tools belong that aren't artisan's tools, which are for crafting. All others are for activities. */
const HARVESTING = ["herbalism kit"];
const CRAFTING = ["poisoner's kit"];
const TOOL_TYPES = ["T", "AT", "INS", "GS"];

const codeOf = ({type}) => `${type ?? ""}`.split("|")[0];
/** One of them, also of a character's own copy of an item, which has them itself. */
const ruleOf = (ent, key) => ent[key] ?? ent.foundryFlags?.faleria?.[key];
export const isTool = ent => TOOL_TYPES.includes(codeOf(ent));
export const armorCategoryOf = ent => ruleOf(ent, "armorCategory") ?? null;
/** The codes of the types of damage of a weapon, its usual one first: ["S", "B"] */
export const damageTypesOf = ent => [...new Set([ent.dmgType, ...ruleOf(ent, "damageTypes") ?? []])].filter(Boolean);
/** The category of an official tool. */
export const usualToolCategory = (name, isArtisan) => HARVESTING.includes(name.toLowerCase()) ? "harvesting" : isArtisan || CRAFTING.includes(name.toLowerCase()) ? "crafting" : "activity";
export const toolCategoryOf = ent => isTool(ent) ? ruleOf(ent, "toolCategory") ?? usualToolCategory(`${ent.name}`, codeOf(ent) === "AT") : null;
/** Whether it counts for a key such as "anyArtisansTool" or "anyCraftingTool". */
export const isToolFor = (ent, key) => ({anyTool: true, anyArtisansTool: codeOf(ent) === "AT", anyMusicalInstrument: codeOf(ent) === "INS", anyGamingSet: codeOf(ent) === "GS"})[key] ?? key === anyToolKey(toolCategoryOf(ent));

/**
 * Whether an item of a custom book is a kind of its own, such as "Bear Claw", that a character can be proficient with. A "+1 Bear Claw" isn't:
 * it is a magic one of that kind.
 */
export const isKind = ent => ["none", undefined].includes(ent.rarity) && !ent.baseItem && !ent.packContents;
export const isWeaponKind = ent => !!ent.weaponCategory && isKind(ent);
export const isToolKind = ent => isTool(ent) && isKind(ent);
