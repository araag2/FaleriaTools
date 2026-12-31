import {ARMOR_CATEGORIES} from "../../../characters/model/item-kinds.js";

/** What dropdowns suggest, shared by the types. Options are [value, label] pairs, or texts that are both. */

export const titled = list => list.map(it => [it, it[0].toUpperCase() + it.slice(1)]);

export const ABILITIES = ["str", "dex", "con", "int", "wis", "cha"];
export const ABILITY_NAMES = [["str", "Strength"], ["dex", "Dexterity"], ["con", "Constitution"], ["int", "Intelligence"], ["wis", "Wisdom"], ["cha", "Charisma"]];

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
export const SKILL_OPTIONS = titled(Object.keys(SKILLS));

export const DAMAGE_TYPES = titled(["acid", "bludgeoning", "cold", "fire", "force", "lightning", "necrotic", "piercing", "poison", "psychic", "radiant", "slashing", "thunder"]);
export const CONDITIONS = titled(["blinded", "charmed", "deafened", "exhaustion", "frightened", "grappled", "incapacitated", "invisible", "paralyzed", "petrified", "poisoned", "prone", "restrained", "stunned", "unconscious", "disease"]);
export const CREATURE_TYPES = titled(["aberration", "beast", "celestial", "construct", "dragon", "elemental", "fey", "fiend", "giant", "humanoid", "monstrosity", "ooze", "plant", "undead"]);
export const SIZES = [
	[["T"], "Tiny"], [["S"], "Small"], [["M"], "Medium"], [["L"], "Large"], [["H"], "Huge"], [["G"], "Gargantuan"],
	[["S", "M"], "Small or Medium"], [["H", "G"], "Huge or Gargantuan"],
];
export const ALIGNMENTS = [
	[["L", "G"], "Lawful good"], [["N", "G"], "Neutral good"], [["C", "G"], "Chaotic good"],
	[["L", "N"], "Lawful neutral"], [["N"], "Neutral"], [["C", "N"], "Chaotic neutral"],
	[["L", "E"], "Lawful evil"], [["N", "E"], "Neutral evil"], [["C", "E"], "Chaotic evil"],
	[["U"], "Unaligned"], [["A"], "Any alignment"],
	[["L", "NX", "C", "E"], "Any evil alignment"], [["L", "NX", "C", "NY", "E"], "Any non-good alignment"],
	[["NX", "C", "G", "NY", "E"], "Any non-lawful alignment"], [["C", "G", "NY", "E"], "Any chaotic alignment"],
];

export const LANGUAGES = titled([
	"common", "abyssal", "celestial", "deep speech", "draconic", "druidic", "dwarvish", "elvish", "giant", "gnomish", "goblin", "halfling", "infernal", "orc", "primordial", "sylvan",
	"thieves' cant", "undercommon", "aquan", "auran", "ignan", "terran",
]);
export const TOOLS = titled([
	"alchemist's supplies", "brewer's supplies", "calligrapher's supplies", "carpenter's tools", "cartographer's tools", "cobbler's tools", "cook's utensils", "glassblower's tools",
	"jeweler's tools", "leatherworker's tools", "mason's tools", "painter's supplies", "potter's tools", "smith's tools", "tinker's tools", "weaver's tools", "woodcarver's tools",
	"disguise kit", "forgery kit", "herbalism kit", "navigator's tools", "poisoner's kit", "thieves' tools", "vehicles (land)", "vehicles (water)",
]);
export const WEAPONS = [
	["simple", "Simple weapons"], ["martial", "Martial weapons"], ["firearms", "Firearms"], ["improvised", "Improvised weapons"],
	...titled(["battleaxe", "blowgun", "club", "dagger", "dart", "flail", "glaive", "greataxe", "greatclub", "greatsword", "halberd", "hand crossbow", "handaxe", "heavy crossbow", "javelin",
		"lance", "light crossbow", "light hammer", "longbow", "longsword", "mace", "maul", "morningstar", "net", "pike", "quarterstaff", "rapier", "scimitar", "shortbow", "shortsword", "sickle",
		"sling", "spear", "trident", "war pick", "warhammer", "whip"]).map(([name, label]) => [`${name}|phb`, label]),
];
export const ARMORS = [["light", "Light armor"], ["medium", "Medium armor"], ["heavy", "Heavy armor"], ["shield", "Shields"], ...ARMOR_CATEGORIES.map(([it, label]) => [it, `${label} armor`])];

export const DICE = ["1", "1d4", "1d6", "1d8", "1d10", "1d12", "2d4", "2d6", "2d8"];
export const BONUSES = ["+1", "+2", "+3"];
