import {advantage, expertiseIn, language, onHit, psionicPower, uses} from "./help.js";

const psychicBlade = {type: "M", dmgType: "Y", property: ["F", "T"], range: "60"};

export const rogue = {
	class: {
		"Rogue|PHB": {
			"Expertise": expertiseIn(2, ["anyProficientSkill", "thieves' tools"]),
			"Thieves' Cant": language("thieves' cant"),
			"Sneak Attack": onHit("(class + 1) / 2", 6, null, {filter: ["property=finesse", "type=ranged weapon"]}),
			"Cunning Action": {asBonus: ["Dash", "Disengage", "Hide"], activation: "passive"},
			"Steady Aim": {isSwitch: true, lasts: "turn", bonuses: [...advantage("attack", {when: "on"}), {to: "speed", times: 0, when: "on"}]},
			"Reliable Talent": {isReliable: true},
			"Slippery Mind": {savingThrowProficiencies: [{wis: true}]},
			"Stroke of Luck": uses(1, "short"),
		},
	},
	casting: {"Rogue|PHB/Arcane Trickster|PHB": {schools: ["E", "I"], free: {3: 1, 8: 2, 14: 3, 20: 4}}},
	subclass: {
		"Rogue|PHB/Soulknife|TCE": {
			"Psionic Power": psionicPower,
			"Psychic Blades": {activation: "passive", attacks: [{name: "Psychic Blade", dmg1: "1d6", ...psychicBlade}, {name: "Second Psychic Blade", dmg1: "1d4", unit: "bonus", ...psychicBlade}]},
		},
	},
};
