import {allBut, bonus, flat, language, moving, once, perRest, roll, uses, usesOf, whileOn} from "./help.js";

const POINT = "Sorcery Point";
const points = more => uses("'Sorcery Points'", "long", more);
/** Wings that stay until the sorcerer lets them go. */
const wings = value => ({isSwitch: true, lasts: "always", bonuses: moving("fly", value, whileOn)});

export const sorcerer = {
	class: {
		"Sorcerer|PHB": {
			"Font of Magic": {...points(), pool: [POINT], activation: "bonus", gives: "slots", atLevel: {20: points({short: 4})}},
		},
	},
	/** In Faleria, sorcerers cast with points by default. This is the column of its table: spells, metamagic and everything else spend from the same pool. */
	casting: {"Sorcerer|PHB": {points: [0, 4, 8, 17, 21, 32, 38, 45, 52, 66, 74, 84, 90, 96, 101, 109, 116, 124, 132, 142, 153]}},
	/** Optional features that every sorcerer of Faleria has. */
	given: {"Sorcerer|PHB": ["Sorcerous Versatility", "Magical Guidance"]},
	subclass: {
		"Sorcerer|PHB/Aberrant Mind|TCE": {
			"Psychic Defenses": {resist: ["psychic"]},
			"Revelation in Flesh": {cost: {name: POINT, amountMin: 1, amountMax: 4}, isSwitch: true, bonuses: [...moving("fly", "speed", whileOn), ...moving("swim", "2 * speed", whileOn)]},
			"Warping Implosion": {...once(POINT, 5), ...roll(3, 10, 0, {type: "force"})},
		},
		"Sorcerer|PHB/Clockwork Soul|TCE": {
			"Restore Balance": usesOf("prof"),
			"Trance of Order": once(POINT, 5),
			"Clockwork Cavalcade": once(POINT, 7),
		},
		"Sorcerer|PHB/Divine Soul|XGE": {
			"Favored by the Gods": {...perRest, ...roll(2, 4)},
			"Otherworldly Wings": wings(30),
			"Unearthly Recovery": {...once(), ...flat("hp / 2", "healing")},
		},
		"Sorcerer|PHB/Draconic|PHB": {
			"Dragon Ancestor": {...language("draconic"), element: {key: "ancestry", label: "Damage of your dragon", from: ["acid", "cold", "fire", "lightning", "poison"]}},
			"Draconic Resilience": {bonuses: [...bonus("hp", "class"), ...bonus("ac.base", "13 + dex", {when: "no armor"})]},
			"Elemental Affinity": {isSwitch: true, activation: "other", whileOn: {resist: ["$ancestry"]}, bonuses: bonus("spell.damage", "cha", {filter: "damage type=$ancestry"})},
			"Dragon Wings": wings("speed"),
		},
		"Sorcerer|PHB/Shadow|XGE": {
			"Eyes of the Dark": {darkvision: 120},
			"Strength of the Grave": once(),
			"Umbral Form": {isSwitch: true, whileOn: {resist: allBut("force", "radiant")}},
		},
		"Sorcerer|PHB/Storm|XGE": {
			"Wind Speaker": language("primordial"),
			"Heart of the Storm": {resist: ["lightning", "thunder"], ...flat("class / 2", null, "lightning")},
			"Wind Soul": {immune: ["lightning", "thunder"], bonuses: moving("fly", 60)},
		},
		"Sorcerer|PHB/Wild|PHB": {
			"Tides of Chaos": once(),
			"Bend Luck": roll(1, 4),
		},
	},
};
