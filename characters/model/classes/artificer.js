import {advantage, bonus, extraAttack, heavyArmor, martialWeapons, onHit, tool, uses} from "./help.js";

const attuned = count => ({bonuses: bonus("attunement", count)});

export const artificer = {
	class: {
		"Artificer|TCE": {
			"Magical Tinkering": uses("max(1, int)", "never"),
			"Infuse Item": {infuses: "'Infused Items'", activation: "passive"},
			"Flash of Genius": uses("max(1, int)", "long"),
			"Magic Item Adept": attuned(4),
			"Magic Item Savant": attuned(5),
			"Magic Item Master": attuned(6),
			"Spell-Storing Item": uses("max(2, 2 * int)", "long"),
			"Soul of Artifice": {bonuses: bonus("save", "attuned")},
		},
	},
	subclass: {
		"Artificer|TCE/Alchemist|TCE": {
			"Tool Proficiency": tool("alchemist's supplies"),
		},
		"Artificer|TCE/Armorer|TCE": {
			"Tools of the Trade": {...heavyArmor, ...tool("smith's tools")},
			"Armor Model": {parts: ["Guardian", "Infiltrator"]},
			"Guardian": {
				parts: ["Defensive Field"],
				isSwitch: true,
				lasts: "always",
				group: "armor model",
				attacks: [{name: "Thunder Gauntlets", type: "M", dmg1: "1d8", dmgType: "T", abilities: ["int"], when: "on"}],
			},
			"Defensive Field": {...uses("prof", "long"), roll: {count: 0, plus: "class", is: "temporary"}},
			"Infiltrator": {
				isSwitch: true,
				lasts: "always",
				group: "armor model",
				bonuses: [...bonus("speed", 5, {when: "on"}), ...advantage("skill.stealth", {when: "on"})],
				attacks: [{name: "Lightning Launcher", type: "R", range: "90/300", dmg1: "1d6", dmgType: "L", abilities: ["int"], when: "on"}],
				...onHit(1, 6, "lightning", {when: "on", with: "Lightning Launcher"}),
			},
			"Extra Attack": extraAttack(),
			"Armor Modifications": {infusesMore: 2},
		},
		"Artificer|TCE/Artillerist|TCE": {
			"Tool Proficiency": tool("woodcarver's tools"),
		},
		"Artificer|TCE/Battle Smith|TCE": {
			"Tool Proficiency": tool("smith's tools"),
			"Battle Ready": {...martialWeapons, weapons: {abilities: ["int"], filter: "miscellaneous=magic"}},
			"Extra Attack": extraAttack(),
			"Arcane Jolt": {...uses("max(1, int)", "long"), ...onHit(2, 6, "force", {filter: "miscellaneous=magic"}), atLevel: {15: onHit(4, 6, "force", {filter: "miscellaneous=magic"})}},
		},
	},
};
