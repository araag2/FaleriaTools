import {bonus, heavyArmor, martialWeapons, onHit, skillOf, uses} from "./help.js";

const channel = count => uses(count, "short");
const divineStrike = type => ({...onHit(1, 8, type, {filter: "type=melee weapon;ranged weapon"}), atLevel: {14: onHit(2, 8, type, {filter: "type=melee weapon;ranged weapon"})}});
const potentSpellcasting = {bonuses: bonus("spell.damage", "wis", {filter: "level=0"})};

export const cleric = {
	class: {
		"Cleric|PHB": {
			"Channel Divinity": {...channel(1), pool: ["Channel Divinity"], activation: "passive", atLevel: {6: channel(2), 18: channel(3)}},
			"Channel Divinity: Harness Divine Power": {...uses(1, "long"), recover: {levels: "(prof + 1) / 2", isOne: true}, atLevel: {6: uses(2, "long"), 18: uses(3, "long")}},
			"Blessed Strikes": onHit(1, 8, "radiant"),
			"Divine Intervention": uses(1, "long"),
		},
	},
	subclass: {
		"Cleric|PHB/Forge|XGE": {
			"Bonus Proficiency": {...heavyArmor, toolProficiencies: [{"smith's tools": true}]},
			"Blessing of the Forge": uses(1, "long"),
			"Divine Strike": divineStrike("fire"),
		},
		"Cleric|PHB/Arcana|SCAG": {
			"Arcane Initiate": {skillProficiencies: [{arcana: true}]},
			"Potent Spellcasting": potentSpellcasting,
		},
		"Cleric|PHB/Grave|XGE": {
			"Eyes of the Grave": uses("max(1, wis)", "long"),
			"Potent Spellcasting": potentSpellcasting,
		},
		"Cleric|PHB/Knowledge|PHB": {
			"Blessings of Knowledge": {languageProficiencies: [{any: 2}], expertise: [{choose: {from: ["arcana", "history", "nature", "religion"], count: 2}}]},
			"Potent Spellcasting": potentSpellcasting,
		},
		"Cleric|PHB/Life|PHB": {
			"Bonus Proficiency": heavyArmor,
			"Divine Strike": divineStrike("radiant"),
		},
		"Cleric|PHB/Light|PHB": {
			"Warding Flare": uses("max(1, wis)", "long"),
			"Potent Spellcasting": potentSpellcasting,
		},
		"Cleric|PHB/Nature|PHB": {
			"Acolyte of Nature": skillOf(["animal handling", "nature", "survival"]),
			"Bonus Proficiency": heavyArmor,
			"Divine Strike": divineStrike(null),
		},
		"Cleric|PHB/Order|TCE": {
			"Bonus Proficiencies": {...heavyArmor, ...skillOf(["intimidation", "persuasion"])},
			"Divine Strike": divineStrike("psychic"),
		},
		"Cleric|PHB/Peace|TCE": {
			"Implement of Peace": skillOf(["insight", "performance", "persuasion"]),
			"Emboldening Bond": uses("prof", "long"),
			"Potent Spellcasting": potentSpellcasting,
		},
		"Cleric|PHB/Tempest|PHB": {
			"Bonus Proficiencies": {...heavyArmor, ...martialWeapons},
			"Wrath of the Storm": uses("max(1, wis)", "long"),
			"Divine Strike": divineStrike("thunder"),
		},
		"Cleric|PHB/Trickery|PHB": {
			"Divine Strike": divineStrike("poison"),
		},
		"Cleric|PHB/Twilight|TCE": {
			"Bonus Proficiencies": {...heavyArmor, ...martialWeapons},
			"Eyes of Night": {darkvision: 300},
			"Divine Strike": divineStrike("radiant"),
		},
		"Cleric|PHB/War|PHB": {
			"Bonus Proficiencies": {...heavyArmor, ...martialWeapons},
			"War Priest": {...uses("max(1, wis)", "long"), bonusAttack: {note: "War Priest, after the Attack action"}},
			"Divine Strike": divineStrike(null),
		},
	},
};
