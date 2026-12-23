import {bonus, castsFree, expertiseIn, extraAttack, moving, onHit, onWeaponHit, once, perRest, resistOneOf, roll, skillOf, uses, usesOf, whileOn} from "./help.js";

const wisdomSave = {savingThrowProficiencies: [{wis: true}]};
const strikes = die => onWeaponHit(1, die, "psychic");
const wanderer = {
	"Dreadful Strikes": {...strikes(4), atLevel: {11: strikes(6)}},
	"Otherworldly Glamour": {...skillOf(["deception", "performance", "persuasion"]), bonuses: bonus("check.cha", "max(1, wis)")},
	"Misty Wanderer": {...usesOf("wis"), freeCast: "misty step", activation: "passive"},
};
const planar = count => onWeaponHit(count, 8, "force");
const breath = count => roll(count, 6);
const swarm = die => onHit(1, die, "piercing");
/** The Hunter of the 2024 rules picks one of two again after each rest. */
const prey = rule => ({isSwitch: true, lasts: "always", group: "hunter's prey", activation: "other", ...rule});

export const ranger = {
	class: {
		"Ranger|XPHB": {
			"Favored Enemy": {...uses("'Favored Enemy'", "long"), freeCast: "hunter's mark", activation: "passive"},
			"Weapon Mastery": {masteries: 2},
			"Deft Explorer": {...expertiseIn(1), languageProficiencies: [{any: 2}]},
			"Extra Attack": extraAttack(),
			"Roving": {bonuses: [...bonus("speed", 10, {when: "no heavy armor"}), ...moving(["climb", "swim"])]},
			"Expertise": expertiseIn(2),
			"Tireless": {...usesOf("wis"), ...roll(1, 8, "wis", {is: "temporary"})},
			"Nature's Veil": usesOf("wis"),
			"Feral Senses": {blindsight: 30},
		},
	},
	option: {
		"Hunter's Prey/Colossus Slayer": onWeaponHit(1, 8),
	},
	subclass: {
		"Ranger|XPHB/Drakewarden|FTD": {
			"Draconic Gift": {languageProficiencies: [{any: 1}]},
			"Drake Companion": once(1),
			"Bond of Fang and Scale": resistOneOf(["acid", "cold", "fire", "lightning", "poison"]),
			"Drake's Breath": {...once(3), ...breath(8), atLevel: {15: breath(10)}},
			"Perfected Bond": usesOf("prof"),
		},
		"Ranger|XPHB/Fey Wanderer|TCE": {...wanderer, "Fey Reinforcements": castsFree(["summon fey|tce"])},
		"Ranger|XPHB/Fey Wanderer|XPHB": {...wanderer, "Fey Reinforcements": castsFree(["summon fey|xphb"])},
		"Ranger|XPHB/Gloom Stalker|XGE": {
			"Dread Ambusher": {bonuses: bonus("initiative", "wis")},
			"Umbral Sight": {extendsDarkvision: 30},
			"Iron Mind": wisdomSave,
		},
		"Ranger|XPHB/Gloom Stalker|XPHB": {
			"Dread Ambusher": {bonuses: bonus("initiative", "wis"), parts: {"Dreadful Strike": {...usesOf("wis"), activation: "other", ...onWeaponHit(2, 6, "psychic"), atLevel: {11: onWeaponHit(2, 8, "psychic")}}}},
			"Umbral Sight": {extendsDarkvision: 60},
			"Iron Mind": wisdomSave,
		},
		"Ranger|XPHB/Horizon Walker|XGE": {
			"Detect Portal": perRest,
			"Planar Warrior": {...planar(1), atLevel: {11: planar(2)}},
			"Ethereal Step": perRest,
		},
		"Ranger|XPHB/Hunter|XPHB": {
			"Hunter's Prey": {parts: {"Colossus Slayer": prey(onWeaponHit(1, 8, null, whileOn)), "Horde Breaker": prey()}},
		},
		"Ranger|XPHB/Monster Slayer|XGE": {
			"Hunter's Sense": usesOf("wis"),
			"Slayer's Prey": onWeaponHit(1, 6),
			"Supernatural Defense": roll(1, 6),
			"Magic-User's Nemesis": perRest,
		},
		"Ranger|XPHB/Swarmkeeper|TCE": {
			"Gathered Swarm": {...swarm(6), atLevel: {11: swarm(8)}},
			"Writhing Tide": {...usesOf("prof"), isSwitch: true, bonuses: moving("fly", 10, whileOn)},
			"Swarming Dispersal": usesOf("prof"),
		},
	},
};
