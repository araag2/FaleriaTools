import {DAMAGE, ONE_HANDED, advantage, bonus, flat, martialWeapons, moving, onHit, once, perRest, resistOneOf, roll, uses, usesOf, whileOn} from "./help.js";

/** The hex weapon, and with the Pact of the Blade also every pact weapon. */
const HEX = "mark=hex;pact";
const agonizing = {bonuses: bonus("spell.damage", "cha", {filter: "name=eldritch blast"})};
const PACT_OF_THE_BLADE = {marks: {id: "pact", label: "Pact weapon", count: 1, filter: "type=melee weapon", isAutomatic: true}, weaponProficiencies: [{all: {fromFilter: "mark=pact"}}]};
/** The slot that it takes is always one of the pact, which are all of the same level. */
const eldritchSmite = {cost: {slot: 1, isPact: true}, activation: "other", ...onHit("1 + pact", 8, "force", {filter: "mark=pact"})};
const eldritchMind = {bonuses: advantage("concentration")};
const tentacle = count => roll(count, 8, 0, {type: "cold"});
const coil = count => roll(count, 8, 0, {is: "reduction"});
const thirsting = count => ({bonuses: bonus("attacks", count, {filter: "mark=pact"})});

export const warlock = {
	class: {
		"Warlock|PHB": {
			"Mystic Arcanum (6th level)": {activation: "passive"},
			"Eldritch Master": {...once(), gives: "pact"},
		},
	},
	optionalfeature: {
		"Pact of the Blade|PHB": PACT_OF_THE_BLADE,
		"Pact of the Talisman|TCE": uses("prof", "long", {die: "1d4"}),
		"Pact of the Blade|XPHB": {...PACT_OF_THE_BLADE, weapons: {abilities: ["cha"], filter: "mark=pact"}},
		"Agonizing Blast|PHB": agonizing,
		"Agonizing Blast|XPHB": agonizing,
		"Devil's Sight|PHB": {darkvision: 120},
		"Devil's Sight|XPHB": {darkvision: 120},
		"Improved Pact Weapon|XGE": {marks: {id: "pact", filter: ["type=melee weapon", "name=shortbow;longbow;light crossbow;heavy crossbow"]}, bonuses: bonus(["attack", "damage"], 1, {filter: "mark=pact|miscellaneous=!bonus"})},
		"Thirsting Blade|PHB": thirsting(2),
		"Thirsting Blade|XPHB": thirsting(2),
		"Devouring Blade|XPHB": thirsting(3),
		"Lifedrinker|PHB": {bonuses: bonus("damage", "max(1, cha)", {filter: "mark=pact"})},
		"Lifedrinker|XPHB": onHit(1, 6, "necrotic", {filter: "mark=pact"}),
		"Gift of the Depths|XGE": {bonuses: moving("swim")},
		"Gift of the Depths|XPHB": {bonuses: moving("swim")},
		"Protection of the Talisman|TCE": uses("prof", "long", {die: "1d4"}),
		"Bond of the Talisman|TCE": uses("prof", "long"),
		"Eldritch Mind|TCE": eldritchMind,
		"Eldritch Mind|XPHB": eldritchMind,
		"Eldritch Smite|XGE": eldritchSmite,
		"Eldritch Smite|XPHB": eldritchSmite,
		"Cloak of Flies|XGE": {...perRest, isSwitch: true, bonuses: advantage("skill.intimidation", whileOn), ...flat("max(0, cha)", null, "poison")},
		"Ghostly Gaze|XGE": perRest,
		"Tomb of Levistus|XGE": {...perRest, ...flat("10 * class", "temporary")},
	},
	subclass: {
		"Warlock|PHB/Archfey|PHB": {
			"Fey Presence": perRest,
			"Misty Escape": perRest,
			"Beguiling Defenses": {conditionImmune: ["charmed"]},
			"Dark Delirium": perRest,
		},
		"Warlock|PHB/Celestial|XGE": {
			"Healing Light": {...uses("1 + class", "long", {die: "1d6", most: "max(1, cha)"}), asks: "dice"},
			"Radiant Soul": {resist: ["radiant"], bonuses: bonus("spell.damage", "cha", {filter: "damage type=radiant;fire"})},
			"Celestial Resilience": flat("class + cha", "temporary"),
			"Searing Vengeance": {...once(), ...flat("hp / 2", "healing")},
		},
		"Warlock|PHB/Fathomless|TCE": {
			"Tentacle of the Deeps": {...usesOf("prof"), ...tentacle(1), atLevel: {10: tentacle(2)}},
			"Gift of the Sea": {bonuses: moving("swim", 40)},
			"Oceanic Soul": {resist: ["cold"]},
			"Guardian Coil": {...coil(1), atLevel: {10: coil(2)}},
			"Grasping Tentacles": flat("class", "temporary"),
			"Fathomless Plunge": perRest,
		},
		"Warlock|PHB/Fiend|PHB": {
			"Dark One's Blessing": flat("max(1, cha + class)", "temporary"),
			"Dark One's Own Luck": {...perRest, ...roll(1, 10)},
			"Fiendish Resilience": resistOneOf(DAMAGE),
			"Hurl Through Hell": {...once(), ...roll(10, 10, 0, {type: "psychic"})},
		},
		"Warlock|PHB/Genie|TCE": {
			"Genie's Vessel": {
				element: {key: "genie", by: "spells/which", values: {"Dao": "bludgeoning", "Djinni": "thunder", "Efreeti": "fire", "Marid": "cold"}},
				parts: {"Bottled Respite": once(), "Genie's Wrath": onHit(0, 0, "$genie", {plus: "prof"})},
			},
			"Elemental Gift": {resist: ["$genie"], ...usesOf("prof"), isSwitch: true, bonuses: moving("fly", 30, whileOn)},
			"Limited Wish": uses(1, "never"),
		},
		"Warlock|PHB/Great Old One|PHB": {
			"Entropic Ward": perRest,
			"Thought Shield": {resist: ["psychic"]},
		},
		"Warlock|PHB/Undying|SCAG": {
			"Defy Death": {...once(), ...roll(1, 8, "con", {is: "healing"})},
			"Indestructible Life": {...perRest, ...roll(1, 8, "class", {is: "healing"})},
		},
		"Warlock|PHB/Hexblade|XGE": {
			"Hexblade's Curse": {...perRest, isSwitch: true, bonuses: [...bonus("damage", "prof", {when: "on"}), {to: "critical.from", value: 19, when: "on"}]},
			"Hex Warrior": {
				armorProficiencies: [{medium: true, shield: true}],
				...martialWeapons,
				marks: {id: "hex", label: "Hex weapon", count: 1, filter: ONE_HANDED, isAutomatic: true},
				weapons: {abilities: ["cha"], filter: HEX},
			},
			"Accursed Specter": once(),
		},
	},
};
