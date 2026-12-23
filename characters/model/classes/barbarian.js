import {PHYSICAL, advantage, allBut, bonus, extraAttack, flat, moving, onWeaponHit, once, perRest, roll, skillOf, uses, usesOf} from "./help.js";

const SKILLS = ["animal handling", "athletics", "intimidation", "nature", "perception", "survival"];
const RAGING = ["on", "no heavy armor"];
/** The natural weapons of the Path of the Beast: one of them each time the character rages. */
const beast = weapon => ({isSwitch: true, group: "beast", attacks: [{type: "M", ...weapon, when: "on"}]});
const shield = count => roll(count, 6, 0, {is: "reduction"});
const sea = count => roll(count, 6, 0, {type: "lightning"});

export const barbarian = {
	class: {
		"Barbarian|PHB": {
			"Rage": {
				...uses("'Rages'", "long"),
				isSwitch: true,
				whileOn: {resist: PHYSICAL},
				bonuses: [...bonus("damage.melee.str", "'Rage Damage'", {when: RAGING}), ...advantage(["check.str", "save.str"], {when: RAGING})],
			},
			"Unarmored Defense": {bonuses: bonus("ac.base", "10 + dex + con", {when: "no armor"})},
			"Danger Sense": {bonuses: advantage("save.dex")},
			"Reckless Attack": {isSwitch: true, lasts: "turn", bonuses: advantage("attack.melee.str", {when: "on"})},
			"Primal Knowledge": {...skillOf(SKILLS), atLevel: {10: skillOf(SKILLS, 2)}},
			"Extra Attack": extraAttack(),
			"Fast Movement": {bonuses: bonus("speed", 10, {when: "no heavy armor"})},
			"Feral Instinct": {bonuses: advantage("initiative")},
			"Brutal Critical (1 die)": {bonuses: bonus("critical.melee", 1), atLevel: {13: {bonuses: bonus("critical.melee", 2)}, 17: {bonuses: bonus("critical.melee", 3)}}},
			"Primal Champion": {bonuses: [...bonus(["str", "con"], 4, {max: 24}), ...bonus(["str.max", "con.max"], 24)]},
		},
	},
	subclass: {
		"Barbarian|PHB/Ancestral Guardian|XGE": {
			"Spirit Shield": {...shield(2), atLevel: {10: shield(3), 14: shield(4)}},
			"Consult the Spirits": perRest,
		},
		"Barbarian|PHB/Battlerager|SCAG": {
			"Battlerager Armor": {attacks: [{name: "Armor spikes", type: "M", dmg1: "1d4", dmgType: "P", unit: "bonus", isProficient: true, when: "armor"}]},
			"Reckless Abandon": flat("max(1, con)", "temporary"),
			"Battlerager Charge": {asBonus: ["Dash"], activation: "passive"},
		},
		"Barbarian|PHB/Beast|TCE": {
			"Form of the Beast": {parts: ["Bite", "Claws", "Tail"]},
			"Bite": beast({name: "Bite", dmg1: "1d8", dmgType: "P"}),
			"Claws": beast({name: "Claws", dmg1: "1d6", dmgType: "S"}),
			"Tail": beast({name: "Tail", dmg1: "1d8", dmgType: "P", property: ["R"]}),
			"Infectious Fury": {...usesOf("prof"), ...roll(2, 12, 0, {type: "psychic"})},
			"Call the Hunt": usesOf("prof"),
		},
		"Barbarian|PHB/Berserker|PHB": {
			"Frenzy": {isSwitch: true, activation: "other", bonusAttack: {note: "Frenzy", when: ["on", "raging"], filter: "type=melee weapon"}},
			"Mindless Rage": {whileRaging: {conditionImmune: ["charmed", "frightened"]}},
		},
		"Barbarian|PHB/Zealot|XGE": {
			"Divine Fury": onWeaponHit(1, 6, null, {plus: "class / 2", when: "raging"}),
			"Zealous Presence": once(),
		},
		"Barbarian|PHB/Wild Magic|TCE": {
			"Magic Awareness": usesOf("prof"),
			"Bolstering Magic": {...usesOf("prof"), ...roll(1, 3)},
		},
	},
	option: {
		"Storm Aura/Desert": flat("min(6, 2 + class / 5)", null, "fire"),
		"Storm Aura/Sea": {...sea(1), atLevel: {10: sea(2), 15: sea(3), 20: sea(4)}},
		"Storm Aura/Tundra": flat("min(6, 2 + class / 5)", "temporary"),
		"Storm Soul/Desert": {resist: ["fire"]},
		"Storm Soul/Sea": {resist: ["lightning"], bonuses: moving("swim", 30)},
		"Storm Soul/Tundra": {resist: ["cold"]},
		"Raging Storm/Desert": flat("class / 2", null, "fire"),
		"Totem Spirit/Bear": {whileRaging: {resist: allBut("psychic")}},
		"Totem Spirit/Eagle": {asBonus: ["Dash"], activation: "passive"},
		"Totem Spirit/Elk": {bonuses: bonus("speed", 15, {when: ["raging", "no heavy armor"]})},
		"Aspect of the Beast/Tiger": skillOf(["athletics", "acrobatics", "stealth", "survival"], 2),
		"Totemic Attunement/Eagle": {bonuses: moving("fly", "speed", {when: "raging"})},
	},
};
