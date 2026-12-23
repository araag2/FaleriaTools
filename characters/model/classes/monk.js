import {advantage, allBut, bonus, extraAttack, flat, moving, onHit, once, resistOneOf, roll, tools, uses, usesOf, whileOn} from "./help.js";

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

/** Dice on top of an unarmed strike. */
const onStrike = (type = null, more = {}) => onHit(1, DIE, type, {with: "Unarmed strike", ...more});
const mercy = {
	"Implements of Mercy": {skillProficiencies: [{insight: true, medicine: true}], ...tools("herbalism kit")},
	"Hand of Healing": roll(1, DIE, "wis", {is: "healing"}),
	"Hand of Harm": onStrike("necrotic", {plus: "wis"}),
	"Hand of Ultimate Mercy": {...once(), ...roll(4, 10, "wis", {is: "others"})},
};
const ELEMENTS = ["acid", "cold", "fire", "lightning", "thunder"];
const breath = count => roll(count, DIE);
const discipline = amount => ({cost: {name: FOCUS, amount}});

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
			"Monk's Focus": {...uses("'Focus Points'", "short"), pool: [FOCUS, "Ki"], activation: "passive", atLevel: {15: {atInitiative: 4}}},
			"Unarmored Movement": {bonuses: bonus("speed", "'Unarmored Movement'", {when: UNARMORED})},
			"Uncanny Metabolism": {...uses(1, "long"), ...roll(1, DIE, "class", {is: "healing"}), gives: FOCUS},
			"Deflect Attacks": {...roll(1, 10, "dex + class", {is: "reduction"}), cost: null},
			"Slow Fall": roll(0, 0, "5 * class", {is: "reduction"}),
			"Extra Attack": extraAttack(),
			"Stunning Strike": {activation: "other"},
			"Disciplined Survivor": {savingThrowProficiencies: [{str: true, dex: true, con: true, int: true, wis: true, cha: true}]},
			"Superior Defense": {isSwitch: true, whileOn: {resist: allBut("force")}},
			"Body and Mind": {bonuses: [...bonus(["dex", "wis"], 4, {max: 25}), ...bonus(["dex.max", "wis.max"], 25)]},
		},
	},
	optionalfeature: Object.fromEntries(Object.entries({
		"Breath of Winter": 6,
		"Clench of the North Wind": 3,
		"Eternal Mountain Defense": 5,
		"Fangs of the Fire Snake": 1,
		"Fist of Four Thunders": 2,
		"Flames of the Phoenix": 4,
		"Gong of the Summit": 3,
		"Mist Stance": 4,
		"Ride the Wind": 4,
		"River of Hungry Flame": 5,
		"Rush of the Gale Spirits": 2,
		"Shape the Flowing River": 1,
		"Sweeping Cinder Strike": 2,
		"Unbroken Air": 2,
		"Water Whip": 2,
		"Wave of Rolling Earth": 6,
	}).map(([name, amount]) => [`${name}|PHB`, discipline(amount)])),
	subclass: {
		"Monk|XPHB/Ascendant Dragon|FTD": {
			"Draconic Disciple": {languageProficiencies: [{any: 1}], parts: {"Draconic Presence": once()}},
			"Breath of the Dragon": {...usesOf("prof"), again: {name: FOCUS, amount: 2}, ...breath(2), atLevel: {11: breath(3)}},
			"Wings Unfurled": {...usesOf("prof"), isSwitch: true, lasts: "turn", bonuses: moving("fly", "speed", whileOn)},
			"Aspect of the Wyrm": once(FOCUS, 3),
			"Ascendant Aspect": {blindsight: 10, ...roll(3, 10)},
		},
		"Monk|XPHB/Astral Self|TCE": {
			"Arms of the Astral Self": {isSwitch: true, unarmed: {abilities: ["wis"], when: "on"}, ...roll(2, DIE, 0, {type: "force"})},
			"Visage of the Astral Self": {isSwitch: true, whileOn: {darkvision: 120}, bonuses: advantage(["skill.insight", "skill.intimidation"], whileOn)},
			"Body of the Astral Self": {parts: {"Deflect Energy": roll(1, 10, "wis", {is: "reduction"}), "Empowered Arms": onStrike()}},
			"Awakened Astral Self": {isSwitch: true, bonuses: bonus("ac", 2, whileOn)},
		},
		"Monk|XPHB/Elements|XPHB": {
			"Elemental Attunement": {isSwitch: true, atLevel: {11: {bonuses: moving(["fly", "swim"], "speed", whileOn)}}},
			"Elemental Burst": roll(3, DIE),
			"Elemental Epitome": {...resistOneOf(ELEMENTS), ...onStrike()},
		},
		"Monk|XPHB/Long Death|SCAG": {
			"Touch of Death": flat("max(1, wis + class)", "temporary"),
			"Touch of the Long Death": {cost: {name: FOCUS, amountMin: 1, amountMax: 10}, ...roll(2, 10, 0, {type: "necrotic", isPerCost: true})},
		},
		"Monk|XPHB/Mercy|TCE": mercy,
		"Monk|XPHB/Mercy|XPHB": {...mercy, "Flurry of Healing and Harm": usesOf("wis")},
		"Monk|XPHB/Open Hand|PHB": {
			"Wholeness of Body": {...once(), ...flat("3 * class", "healing")},
			"Quivering Palm": roll(10, 10, 0, {type: "necrotic"}),
		},
		"Monk|XPHB/Open Hand|XPHB": {
			"Wholeness of Body": {...usesOf("wis"), ...roll(1, DIE, "wis", {is: "healing"})},
			"Quivering Palm": roll(10, 12, 0, {type: "force"}),
		},
		"Monk|XPHB/Shadow|XPHB": {
			"Shadow Arts": {extendsDarkvision: 60},
			"Cloak of Shadows": {isSwitch: true},
		},
		"Monk|XPHB/Kensei|XGE": {
			"Path of the Kensei": {parts: ["Kensei Weapons", "Agile Parry", "Kensei's Shot", "Way of the Brush"]},
			"One with the Blade": {parts: ["Deft Strike"]},
			"Kensei Weapons": {parts: ["Agile Parry", "Kensei's Shot", "Way of the Brush"], ...moreKensei(0), atLevel: {6: moreKensei(1), 11: moreKensei(2), 17: moreKensei(3)}},
			"Agile Parry": {isSwitch: true, lasts: "turn", activation: "other", bonuses: bonus("ac", 2, {when: "on"})},
			"Kensei's Shot": onHit(1, 4, null, {filter: "mark=kensei|type=ranged weapon"}),
			"Way of the Brush": {toolProficiencies: [{choose: {from: ["calligrapher's supplies", "painter's supplies"], count: 1}}]},
			"Deft Strike": {...onHit(1, DIE, null, {filter: "mark=kensei"}), cost: {name: FOCUS, amount: 1}},
			"Sharpen the Blade": {isSwitch: true, cost: {name: FOCUS, amount: 3}, bonuses: bonus(["attack", "damage"], 3, {when: "on", filter: "mark=kensei|miscellaneous=!bonus"})},
			"Unerring Accuracy": uses(1, "turn"),
		},
		"Monk|XPHB/Sun Soul|XGE": {
			"Radiant Sun Bolt": {attacks: [{name: "Radiant Sun Bolt", type: "R", range: "30", dmg1: DIE, dmgType: "R", isProficient: true}]},
			"Searing Sunburst": roll(2, 6, 0, {type: "radiant"}),
			"Sun Shield": flat("max(0, 5 + wis)", null, "radiant"),
		},
		"Monk|XPHB/Drunken Master|XGE": {
			"Bonus Proficiencies": {skillProficiencies: [{performance: true}], toolProficiencies: [{"brewer's supplies": true}]},
		},
	},
};
