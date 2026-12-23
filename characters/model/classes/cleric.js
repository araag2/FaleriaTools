import {NONMAGICAL, bonus, flat, heavyArmor, martialWeapons, moving, onHit, onWeaponHit, once, perRest, roll, skillOf, uses, usesOf, whileOn} from "./help.js";

const channel = count => uses(count, "short");
const divineStrike = type => ({...onWeaponHit(1, 8, type), atLevel: {14: onWeaponHit(2, 8, type)}});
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
			"Blessing of the Forge": once(),
			"Soul of the Forge": {resist: ["fire"], bonuses: bonus("ac", 1, {when: "heavy armor"})},
			"Divine Strike": divineStrike("fire"),
			"Saint of Forge and Fire": {immune: ["fire"]},
		},
		"Cleric|PHB/Arcana|SCAG": {
			"Arcane Initiate": {skillProficiencies: [{arcana: true}]},
			"Potent Spellcasting": potentSpellcasting,
		},
		"Cleric|PHB/Grave|XGE": {
			"Eyes of the Grave": usesOf("wis"),
			"Sentinel at Death's Door": usesOf("wis"),
			"Potent Spellcasting": potentSpellcasting,
		},
		"Cleric|PHB/Knowledge|PHB": {
			"Blessings of Knowledge": {languageProficiencies: [{any: 2}], expertise: [{choose: {from: ["arcana", "history", "nature", "religion"], count: 2}}]},
			"Potent Spellcasting": potentSpellcasting,
			"Visions of the Past": perRest,
		},
		"Cleric|PHB/Life|PHB": {
			"Bonus Proficiency": heavyArmor,
			"Disciple of Life": {bonuses: bonus("spell.healing", 2, {perLevel: 1, filter: "level=!0"})},
			"Channel Divinity: Preserve Life": flat("5 * class", "shared"),
			"Divine Strike": divineStrike("radiant"),
		},
		"Cleric|PHB/Light|PHB": {
			"Warding Flare": usesOf("wis"),
			"Channel Divinity: Radiance of the Dawn": roll(2, 10, "class", {type: "radiant"}),
			"Potent Spellcasting": potentSpellcasting,
		},
		"Cleric|PHB/Nature|PHB": {
			"Acolyte of Nature": skillOf(["animal handling", "nature", "survival"]),
			"Bonus Proficiency": heavyArmor,
			"Divine Strike": divineStrike(null),
		},
		"Cleric|PHB/Order|TCE": {
			"Bonus Proficiencies": {...heavyArmor, ...skillOf(["intimidation", "persuasion"])},
			"Embodiment of the Law": usesOf("wis"),
			"Divine Strike": divineStrike("psychic"),
			"Order's Wrath": roll(2, 8, 0, {type: "psychic"}),
		},
		"Cleric|PHB/Peace|TCE": {
			"Implement of Peace": skillOf(["insight", "performance", "persuasion"]),
			"Emboldening Bond": {...usesOf("prof"), ...roll(1, 4)},
			"Channel Divinity: Balm of Peace": roll(2, 6, "wis", {is: "others"}),
			"Potent Spellcasting": potentSpellcasting,
		},
		"Cleric|PHB/Tempest|PHB": {
			"Bonus Proficiencies": {...heavyArmor, ...martialWeapons},
			"Wrath of the Storm": {...usesOf("wis"), ...roll(2, 8, 0, {type: "lightning"})},
			"Divine Strike": divineStrike("thunder"),
			"Stormborn": {bonuses: moving("fly")},
		},
		"Cleric|PHB/Trickery|PHB": {
			"Divine Strike": divineStrike("poison"),
		},
		"Cleric|PHB/Twilight|TCE": {
			"Bonus Proficiencies": {...heavyArmor, ...martialWeapons},
			"Eyes of Night": {darkvision: 300},
			"Channel Divinity: Twilight Sanctuary": roll(1, 6, "class", {is: "temporary"}),
			"Steps of Night": {...usesOf("prof"), isSwitch: true, bonuses: moving("fly", "speed", whileOn)},
			"Divine Strike": divineStrike("radiant"),
		},
		"Cleric|PHB/War|PHB": {
			"Bonus Proficiencies": {...heavyArmor, ...martialWeapons},
			"War Priest": {...usesOf("wis"), bonusAttack: {note: "War Priest, after the Attack action"}},
			"Divine Strike": divineStrike(null),
			"Avatar of Battle": {resist: NONMAGICAL},
		},
	},
};
