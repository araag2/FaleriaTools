import {advantage, bonus, castsFree, extraAttack, flat, heavyArmor, martialWeapons, onHit, once, roll, tools, uses, usesOf} from "./help.js";

const attuned = count => ({bonuses: bonus("attunement", count)});
const model = {isSwitch: true, lasts: "always", group: "armor model"};
const jolt = count => onHit(count, 6, "force", {filter: "miscellaneous=magic"});

export const artificer = {
	class: {
		"Artificer|TCE": {
			"Magical Tinkering": uses("max(1, int)", "never"),
			"Infuse Item": {infuses: "'Infused Items'", activation: "passive"},
			"Flash of Genius": usesOf("int"),
			"Magic Item Adept": attuned(4),
			"Magic Item Savant": attuned(5),
			"Magic Item Master": attuned(6),
			"Spell-Storing Item": uses("max(2, 2 * int)", "long"),
			"Soul of Artifice": {bonuses: bonus("save", "attuned")},
		},
	},
	subclass: {
		"Artificer|TCE/Alchemist|TCE": {
			"Tool Proficiency": tools("alchemist's supplies"),
			"Experimental Elixir": {...once(1), atLevel: {6: uses(2, "long"), 15: uses(3, "long")}},
			"Alchemical Savant": {bonuses: [...bonus("spell.damage", "max(1, int)", {filter: "damage type=acid;fire;necrotic;poison"}), ...bonus("spell.healing", "max(1, int)")]},
			"Restorative Reagents": {...castsFree(["lesser restoration"], "max(1, int)"), ...roll(2, 6, "int", {is: "temporary"}), activation: "passive"},
			"Chemical Mastery": {resist: ["acid", "poison"], conditionImmune: ["poisoned"], ...castsFree(["greater restoration", "heal"])},
		},
		"Artificer|TCE/Armorer|TCE": {
			"Tools of the Trade": {...heavyArmor, ...tools("smith's tools")},
			"Armor Model": {parts: ["Guardian", "Infiltrator"]},
			"Guardian": {
				...model,
				parts: ["Defensive Field"],
				attacks: [{name: "Thunder Gauntlets", type: "M", dmg1: "1d8", dmgType: "T", abilities: ["int"], when: "on"}],
			},
			"Defensive Field": {...usesOf("prof"), ...flat("class", "temporary")},
			"Infiltrator": {
				...model,
				bonuses: [...bonus("speed", 5, {when: "on"}), ...advantage("skill.stealth", {when: "on"})],
				attacks: [{name: "Lightning Launcher", type: "R", range: "90/300", dmg1: "1d6", dmgType: "L", abilities: ["int"], when: "on"}],
				...onHit(1, 6, "lightning", {when: "on", with: "Lightning Launcher"}),
			},
			"Extra Attack": extraAttack(),
			"Armor Modifications": {infusesMore: 2},
			"Perfected Armor": usesOf("prof"),
		},
		"Artificer|TCE/Artillerist|TCE": {
			"Tool Proficiency": tools("woodcarver's tools"),
			"Eldritch Cannon": once(1),
			"Arcane Firearm": {bonuses: [{to: "spell.damage", dice: "1d8"}]},
			"Explosive Cannon": roll(3, 8, 0, {type: "force"}),
		},
		"Artificer|TCE/Battle Smith|TCE": {
			"Tool Proficiency": tools("smith's tools"),
			"Battle Ready": {...martialWeapons, weapons: {abilities: ["int"], filter: "miscellaneous=magic"}},
			"Extra Attack": extraAttack(),
			"Arcane Jolt": {...usesOf("int"), ...jolt(2), atLevel: {15: jolt(4)}},
		},
	},
};
