import {advantage, bonus, extraAttack, skillOf, uses} from "./help.js";

const SKILLS = ["animal handling", "athletics", "intimidation", "nature", "perception", "survival"];
const RAGING = ["on", "no heavy armor"];
/** The natural weapons of the Path of the Beast: one of them each time the character rages. */
const beast = weapon => ({isSwitch: true, group: "beast", attacks: [{type: "M", ...weapon, when: "on"}]});

export const barbarian = {
	class: {
		"Barbarian|PHB": {
			"Rage": {
				...uses("'Rages'", "long"),
				isSwitch: true,
				whileOn: {resist: ["bludgeoning", "piercing", "slashing"]},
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
		"Barbarian|PHB/Battlerager|SCAG": {
			"Battlerager Armor": {attacks: [{name: "Armor spikes", type: "M", dmg1: "1d4", dmgType: "P", unit: "bonus", isProficient: true, when: "armor"}]},
		},
		"Barbarian|PHB/Beast|TCE": {
			"Form of the Beast": {parts: ["Bite", "Claws", "Tail"]},
			"Bite": beast({name: "Bite", dmg1: "1d8", dmgType: "P"}),
			"Claws": beast({name: "Claws", dmg1: "1d6", dmgType: "S"}),
			"Tail": beast({name: "Tail", dmg1: "1d8", dmgType: "P", property: ["R"]}),
		},
	},
};
