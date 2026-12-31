import {TOOL_CATEGORIES, anyToolKey, usualToolCategory} from "./item-kinds.js";

/** The numbers of the game that don't come from a book, and the Faleria rules for ability scores. */

export const sentence = txt => txt ? txt[0].toUpperCase() + txt.slice(1) : txt;

export const ABILITIES = [["str", "Strength"], ["dex", "Dexterity"], ["con", "Constitution"], ["int", "Intelligence"], ["wis", "Wisdom"], ["cha", "Charisma"]];
export const ABILITY_NAMES = Object.fromEntries(ABILITIES);
/** The keys with which the books say what someone resists, and what it can sense. */
export const DEFENSES = ["resist", "immune", "vulnerable", "conditionImmune"];
export const SENSES = ["darkvision", "blindsight", "tremorsense", "truesight"];
/** Without exhaustion, which has levels. */
export const CONDITIONS = ["blinded", "charmed", "deafened", "frightened", "grappled", "incapacitated", "invisible", "paralyzed", "petrified", "poisoned", "prone", "restrained", "stunned", "unconscious"];

export const SKILLS = {
	"acrobatics": "dex",
	"animal handling": "wis",
	"arcana": "int",
	"athletics": "str",
	"deception": "cha",
	"history": "int",
	"insight": "wis",
	"intimidation": "cha",
	"investigation": "int",
	"medicine": "wis",
	"nature": "int",
	"perception": "wis",
	"performance": "cha",
	"persuasion": "cha",
	"religion": "int",
	"sleight of hand": "dex",
	"stealth": "dex",
	"survival": "wis",
};

const ARTISAN = ["alchemist's supplies", "brewer's supplies", "calligrapher's supplies", "carpenter's tools", "cartographer's tools", "cobbler's tools", "cook's utensils", "glassblower's tools", "jeweler's tools", "leatherworker's tools", "mason's tools", "painter's supplies", "potter's tools", "smith's tools", "tinker's tools", "weaver's tools", "woodcarver's tools"];
const GAMES = ["dice set", "dragonchess set", "playing card set", "three-dragon ante set"];
const INSTRUMENTS = ["bagpipes", "drum", "dulcimer", "flute", "horn", "lute", "lyre", "pan flute", "shawm", "viol"];
const KITS = ["disguise kit", "forgery kit", "herbalism kit", "navigator's tools", "poisoner's kit", "thieves' tools", "vehicles (land)", "vehicles (water)"];
const EVERY_TOOL = [...ARTISAN, ...GAMES, ...INSTRUMENTS, ...KITS].sort();
const ofCategory = category => EVERY_TOOL.filter(it => usualToolCategory(it, ARTISAN.includes(it)) === category);
/** What "any tool" and the like can be. The keys are the books' own, and those of the categories of Faleria. */
export const TOOLS = {anyArtisansTool: ARTISAN, anyGamingSet: GAMES, anyMusicalInstrument: INSTRUMENTS, anyTool: EVERY_TOOL, ...Object.fromEntries(TOOL_CATEGORIES.map(([id]) => [anyToolKey(id), ofCategory(id)]))};

export const POINTS = 27;
const COSTS = {8: 0, 9: 1, 10: 2, 11: 3, 12: 4, 13: 5, 14: 7, 15: 9};
export const STANDARD_ARRAY = [15, 14, 13, 12, 10, 8];
/** Points spent on base scores, or null if one is outside 8-15. */
export function pointsSpent (base) {
	const costs = ABILITIES.map(([id]) => COSTS[base[id]]);
	return costs.includes(undefined) ? null : costs.reduce((a, b) => a + b, 0);
}
export const isStandardArray = base => ABILITIES.map(([id]) => base[id]).sort((a, b) => b - a).join() === STANDARD_ARRAY.join();
const valuesOf = bonus => Object.values(bonus).filter(Boolean).sort().join();
const pairsOf = bonus => Object.entries(bonus).filter(([, value]) => value).map(it => it.join()).sort().join(";");
/** The Faleria bonus: +2 and +1, or +1 three times, on any scores. `others` are what the mortal type allows instead, such as {con: 3}. */
export const isBonusComplete = (bonus, others = []) => ["1,1,1", "1,2"].includes(valuesOf(bonus)) || others.some(it => pairsOf(it) === pairsOf(bonus));
/** Whether it still leads to one of these. */
export const isBonusPossible = (bonus, others = []) => ["", "1", "2", "1,1"].includes(valuesOf(bonus)) || isBonusComplete(bonus, others);

export const modifier = score => Math.floor((score - 10) / 2);
export const proficiencyBonus = level => 2 + Math.floor((Math.max(level, 1) - 1) / 4);
const SPELL_LEVELS = ["Cantrip", "1st level", "2nd level", "3rd level"];
export const spellLevelName = level => SPELL_LEVELS[level] ?? `${level}th level`;
/** What a hit die gives when it isn't rolled. */
export const averageOf = faces => faces / 2 + 1;

/** Spell slots by caster level. */
export const SLOTS = [
	[], [2], [3], [4, 2], [4, 3], [4, 3, 2], [4, 3, 3], [4, 3, 3, 1], [4, 3, 3, 2], [4, 3, 3, 3, 1], [4, 3, 3, 3, 2],
	[4, 3, 3, 3, 2, 1], [4, 3, 3, 3, 2, 1], [4, 3, 3, 3, 2, 1, 1], [4, 3, 3, 3, 2, 1, 1], [4, 3, 3, 3, 2, 1, 1, 1], [4, 3, 3, 3, 2, 1, 1, 1],
	[4, 3, 3, 3, 2, 1, 1, 1, 1], [4, 3, 3, 3, 3, 1, 1, 1, 1], [4, 3, 3, 3, 3, 2, 1, 1, 1], [4, 3, 3, 3, 3, 2, 2, 1, 1],
];
/** Points instead of slots, as the Dungeon Master's Guide has them: how many by caster level, and what a spell costs by its level. */
export const SPELL_POINTS = [0, 4, 6, 14, 17, 27, 32, 38, 44, 57, 64, 73, 73, 83, 83, 94, 94, 107, 114, 123, 133];
export const POINT_COSTS = [0, 2, 3, 5, 6, 7, 9, 10, 11, 13];
/** From this level on, points give one spell of each level per long rest. */
export const FIRST_RARE_LEVEL = 6;
/** A warlock's slots: how many, and of which level. */
export const pactSlots = level => ({count: level >= 17 ? 4 : level >= 11 ? 3 : level >= 2 ? 2 : 1, level: Math.min(5, Math.ceil(level / 2))});

/** The caster level of one class: [on its own, together with another class that casts]. */
export function casterLevel (progression, level) {
	switch (progression) {
		case "full": return [level, level];
		case "artificer": return [Math.ceil(level / 2), Math.ceil(level / 2)]; // also the 2024 paladin and ranger
		case "1/2": return [level < 2 ? 0 : Math.ceil(level / 2), Math.floor(level / 2)];
		case "1/3": return [level < 3 ? 0 : Math.ceil(level / 3), Math.floor(level / 3)];
		default: return [0, 0];
	}
}

/** What a book's progression ([0, 2, 2, ...] by level, or {"3": 2, "10": 3}) gives at a level. */
export function atLevel (progression, level) {
	if (Array.isArray(progression)) return progression[level - 1] ?? 0;
	const reached = Object.keys(progression ?? {}).map(Number).filter(it => it <= level);
	return reached.length ? progression[Math.max(...reached)] : 0;
}

/** The level at which a book's progression starts to give something. */
export const firstLevel = progression => Array.isArray(progression) ? progression.findIndex(it => it) + 1 : Math.min(...Object.keys(progression).map(Number));

/** The scores a class needs for multiclassing: one of each group. The 2024 classes need 13 in their primary abilities. */
export function requirementsOf (ent) {
	const toPairs = req => Object.entries(req).filter(([id]) => id in ABILITY_NAMES).map(([id, score]) => [id, score === true ? 13 : score]);
	const primary = ent.primaryAbility ?? [];
	const {or = primary.length > 1 ? primary : [], ...all} = ent.multiclassing?.requirements ?? (primary.length === 1 ? primary[0] : {});
	return [...toPairs(all).map(pair => [pair]), ...(or.length ? [or.flatMap(toPairs)] : [])];
}
/** "Dexterity 13 and Wisdom 13": what it takes to have a class next to another one. */
export const describeRequirements = ent => requirementsOf(ent).map(group => group.map(([id, score]) => `${ABILITY_NAMES[id]} ${score}`).join(" or ")).join(" and ");
