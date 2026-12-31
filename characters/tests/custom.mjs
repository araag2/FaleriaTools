/** Entries of a custom book as the Faleria Editor stores them, for what the format of the books has no place for. */

const inRules = rules => ({foundryFlags: {faleria: rules}});
const make = (name, rest) => ({name, source: "TEST", ...rest});

export const ITEMS = [
	make("Zweihook", {type: "M", rarity: "none", weaponCategory: "martial", dmg1: "1d8", dmgType: "S", property: ["2H"], entries: [], ...inRules({damageTypes: ["B"]})}),
	make("+1 Zweihook", {type: "M", rarity: "uncommon", weaponCategory: "martial", dmg1: "1d8", dmgType: "S", property: ["2H"], bonusWeapon: "+1", entries: [], ...inRules({damageTypes: ["B"]})}),
	make("Zither bow", {type: "R", rarity: "none", weaponCategory: "simple", dmg1: "1d6", dmgType: "P", range: "80/320", ammoType: "pellet", entries: []}),
	make("Zealot's Robes", {type: "LA", rarity: "none", ac: 12, entries: [], ...inRules({armorCategory: "woven"})}),
	make("Zinc sickle", {type: "T", rarity: "none", entries: [], ...inRules({toolCategory: "harvesting"})}),
];

export const SENSES = [make("Stonevision", {entries: ["You see stone."]})];

export const RACES = [make("Zwerg", {
	size: ["M"],
	speed: 30,
	ability: [{con: 2}],
	entries: [{type: "entries", name: "Craft", entries: ["You know a craft."]}],
	...inRules({
		statBonuses: [{con: 3}],
		senses: [{stonevision: 60}],
		toolProficiencies: [{anyHarvestingTool: 1}],
		picks: [{count: 1, from: ["tool/smith's tools", "language/dwarvish", "skill/history", "weapon/zweihook|test", "armor/woven", "other/Stone sense"]}],
	}),
})];

export const SUBRACES = [make("Deep", {
	raceName: "Zwerg",
	raceSource: "TEST",
	ability: [{choose: {weighted: {from: ["str", "dex"], weights: [2, 1]}}}, {choose: {weighted: {from: ["str", "dex", "con"], weights: [1, 1, 1]}}}],
	entries: [],
	additionalSpells: [{ability: {choose: ["int", "wis"]}, known: {_: ["light#c"]}, innate: {3: {daily: {"1e": ["darkness", "misty step"]}}, 5: {rest: {pb: ["shield"]}}}}],
	...inRules({picks: [{count: 2, from: ["skill/any"]}]}),
})];
