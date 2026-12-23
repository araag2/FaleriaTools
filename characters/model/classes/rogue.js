import {advantage, bonus, expertiseIn, language, moving, onHit, once, perRest, psionicPower, roll, spentDie, tools, usesOf, whileOn} from "./help.js";

const psychicBlade = {type: "M", dmgType: "Y", property: ["F", "T"], range: "60"};
const SNEAK_DICE = "(class + 1) / 2";
const SNEAKY = ["property=finesse", "type=ranged weapon"];
const PSIONIC = {name: "Psionic Energy Die", amount: 1};

export const rogue = {
	class: {
		"Rogue|PHB": {
			"Expertise": expertiseIn(2, ["anyProficientSkill", "thieves' tools"]),
			"Thieves' Cant": language("thieves' cant"),
			"Sneak Attack": onHit(SNEAK_DICE, 6, null, {filter: SNEAKY}),
			"Cunning Action": {asBonus: ["Dash", "Disengage", "Hide"], activation: "passive"},
			"Steady Aim": {isSwitch: true, lasts: "turn", bonuses: [...advantage("attack", whileOn), {to: "speed", times: 0, when: "on"}]},
			"Reliable Talent": {isReliable: true},
			"Slippery Mind": {savingThrowProficiencies: [{wis: true}]},
			"Stroke of Luck": perRest,
		},
	},
	casting: {"Rogue|PHB/Arcane Trickster|PHB": {schools: ["E", "I"], free: {3: 1, 8: 2, 14: 3, 20: 4}}},
	subclass: {
		"Rogue|PHB/Arcane Trickster|PHB": {
			"Spell Thief": once(),
		},
		"Rogue|PHB/Assassin|PHB": {
			"Bonus Proficiencies": tools("disguise kit", "poisoner's kit"),
		},
		"Rogue|PHB/Inquisitive|XGE": {
			"Eye for Detail": {asBonus: ["Search"], activation: "passive"},
			"Unerring Eye": usesOf("wis"),
			"Eye for Weakness": onHit(3, 6, null, {filter: SNEAKY}),
		},
		"Rogue|PHB/Mastermind|XGE": {
			"Master of Intrigue": {toolProficiencies: [{"disguise kit": true, "forgery kit": true, "anyGamingSet": 1}], languageProficiencies: [{any: 2}]},
			"Master of Tactics": {asBonus: ["Help"], activation: "passive"},
		},
		"Rogue|PHB/Phantom|TCE": {
			"Whispers of the Dead": {skillToolLanguageProficiencies: [{choose: {from: ["anySkill", "anyTool"], count: 1}}]},
			"Wails from the Grave": {...usesOf("prof"), ...roll(`(${SNEAK_DICE} + 1) / 2`, 6, 0, {type: "necrotic"})},
			"Ghost Walk": {...once(), isSwitch: true, bonuses: moving("fly", 10, whileOn)},
		},
		"Rogue|PHB/Scout|XGE": {
			"Survivalist": {skillProficiencies: [{nature: true, survival: true}], expertise: [{nature: true, survival: true}]},
			"Superior Mobility": {bonuses: bonus("speed", 10)},
			"Ambush Master": {bonuses: advantage("initiative")},
		},
		"Rogue|PHB/Soulknife|TCE": {
			"Psionic Power": psionicPower,
			"Psychic Blades": {activation: "passive", attacks: [{name: "Psychic Blade", dmg1: "1d6", ...psychicBlade}, {name: "Second Psychic Blade", dmg1: "1d4", unit: "bonus", ...psychicBlade}]},
			"Soul Blades": {parts: {"Homing Strikes": {cost: PSIONIC, ...spentDie(), activation: "other"}, "Psychic Teleportation": {cost: PSIONIC, ...spentDie()}}},
			"Psychic Veil": once(PSIONIC.name),
			"Rend Mind": {...once(PSIONIC.name, 3), activation: "other"},
		},
		"Rogue|PHB/Swashbuckler|XGE": {
			"Rakish Audacity": {bonuses: bonus("initiative", "cha")},
			"Master Duelist": perRest,
		},
		"Rogue|PHB/Thief|PHB": {
			"Second-Story Work": {bonuses: moving("climb")},
		},
	},
};
