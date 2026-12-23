import {bonus, extraAttack, onHit, roll, uses} from "./help.js";

const UNARMORED = ["no armor", "no shield"];
const MONK_WEAPONS = ["type=simple weapon|type=melee weapon", "type=martial weapon|type=melee weapon|property=light", "mark=kensei"];
const DIE = "'Martial Arts'";
const FOCUS = "Focus Point";
/** What a kensei weapon can be: neither heavy nor special, or the longbow. */
const kensei = type => [`type=${type} weapon|property=!heavy|property=!special`, ...type === "ranged" ? ["name=longbow"] : []];
const moreKensei = count => ({kinds: {mark: "kensei",
	picks: [
		{key: "melee", label: "Kensei weapon, melee", count: 1, filter: kensei("melee")},
		{key: "ranged", label: "Kensei weapon, ranged", count: 1, filter: kensei("ranged")},
		{key: "more", label: "More kensei weapons", count, filter: [...kensei("melee"), ...kensei("ranged")]},
	]}});

export const monk = {
	class: {
		"Monk|XPHB": {
			"Martial Arts": {
				unarmed: {die: DIE, abilities: ["dex"], when: UNARMORED},
				weapons: {die: DIE, abilities: ["dex"], when: UNARMORED, filter: MONK_WEAPONS},
				activation: "passive",
				bonusAttack: {with: "unarmed", note: "Martial Arts", when: UNARMORED},
			},
			"Unarmored Defense": {bonuses: bonus("ac.base", "10 + dex + wis", {when: UNARMORED})},
			"Monk's Focus": {...uses("'Focus Points'", "short"), pool: [FOCUS, "Ki"], activation: "passive"},
			"Unarmored Movement": {bonuses: bonus("speed", "'Unarmored Movement'", {when: UNARMORED})},
			"Uncanny Metabolism": {...uses(1, "long"), ...roll(1, DIE, "class", {is: "healing"}), gives: FOCUS},
			"Deflect Attacks": {...roll(1, 10, "dex + class", {is: "reduction"}), cost: null},
			"Slow Fall": roll(0, 0, "5 * class", {is: "reduction"}),
			"Extra Attack": extraAttack(),
			"Stunning Strike": {activation: "other"},
			"Disciplined Survivor": {savingThrowProficiencies: [{str: true, dex: true, con: true, int: true, wis: true, cha: true}]},
			"Superior Defense": {isSwitch: true, whileOn: {resist: ["acid", "bludgeoning", "cold", "fire", "lightning", "necrotic", "piercing", "poison", "psychic", "radiant", "slashing", "thunder"]}},
			"Body and Mind": {bonuses: [...bonus(["dex", "wis"], 4, {max: 25}), ...bonus(["dex.max", "wis.max"], 25)]},
		},
	},
	subclass: {
		"Monk|XPHB/Kensei|XGE": {
			"Path of the Kensei": {parts: ["Kensei Weapons", "Agile Parry", "Kensei's Shot", "Way of the Brush"]},
			"One with the Blade": {parts: ["Deft Strike"]},
			"Kensei Weapons": {parts: ["Agile Parry", "Kensei's Shot", "Way of the Brush"], ...moreKensei(0), atLevel: {6: moreKensei(1), 11: moreKensei(2), 17: moreKensei(3)}},
			"Agile Parry": {isSwitch: true, lasts: "turn", activation: "other", bonuses: bonus("ac", 2, {when: "on"})},
			"Kensei's Shot": onHit(1, 4, null, {filter: "mark=kensei|type=ranged weapon"}),
			"Way of the Brush": {toolProficiencies: [{choose: {from: ["calligrapher's supplies", "painter's supplies"], count: 1}}]},
			"Deft Strike": {...onHit(1, DIE, null, {filter: "mark=kensei"}), cost: {name: FOCUS, amount: 1}},
			"Sharpen the Blade": {isSwitch: true, cost: {name: FOCUS, amount: 3}, bonuses: bonus(["attack", "damage"], 3, {when: "on", filter: "mark=kensei|miscellaneous=!bonus"})},
		},
		"Monk|XPHB/Sun Soul|XGE": {
			"Radiant Sun Bolt": {attacks: [{name: "Radiant Sun Bolt", type: "R", range: "30", dmg1: DIE, dmgType: "R", isProficient: true}]},
		},
		"Monk|XPHB/Drunken Master|XGE": {
			"Bonus Proficiencies": {skillProficiencies: [{performance: true}], toolProficiencies: [{"brewer's supplies": true}]},
		},
	},
};
