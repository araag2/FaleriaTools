import {advantage, bonus, castsFree, extraAttack, flat, once, perRest, roll, uses, usesOf} from "./help.js";

const SONG = ["on", "no shield", "light or no armor"];
const bladesong = [...bonus("ac", "max(1, int)", {when: SONG}), ...bonus("speed", 10, {when: SONG}), ...advantage("skill.acrobatics", {when: SONG}), ...bonus("concentration", "max(1, int)", {when: SONG})];

export const wizard = {
	class: {
		"Wizard|PHB": {
			"Arcane Recovery": {...once(), activation: "other", recover: {levels: "(class + 1) / 2"}},
			/** Spells from the spellbook, and how they can be cast. */
			"Spell Mastery": {activation: "passive", masters: [{key: "1", label: "Spell Mastery, 1st level", level: 1, count: 1, use: {will: true}}, {key: "2", label: "Spell Mastery, 2nd level", level: 2, count: 1, use: {will: true}}]},
			"Signature Spells": {activation: "passive", masters: [{key: "signature", label: "Signature Spells", level: 3, count: 2, use: {max: "1", per: "short"}}]},
		},
	},
	subclass: {
		"Wizard|PHB/Abjuration|PHB": {
			"Arcane Ward": uses("2 * class + int", "long", {unit: "hit points"}),
		},
		"Wizard|PHB/Conjuration|PHB": {
			"Benign Transposition": once(),
		},
		"Wizard|PHB/Divination|PHB": {
			"Portent": {...uses(2, "long"), atLevel: {14: uses(3, "long")}},
			"The Third Eye": perRest,
		},
		"Wizard|PHB/Evocation|PHB": {
			"Empowered Evocation": {bonuses: bonus("spell.damage", "int", {filter: "school=evocation"})},
		},
		"Wizard|PHB/Illusion|PHB": {
			"Illusory Self": perRest,
		},
		"Wizard|PHB/Necromancy|PHB": {
			"Inured to Undeath": {resist: ["necrotic"]},
		},
		"Wizard|PHB/Scribes|TCE": {
			"Awakened Spellbook": once(),
			"Manifest Mind": usesOf("prof"),
			"One with the Word": {...once(), bonuses: advantage("skill.arcana")},
		},
		"Wizard|PHB/Transmutation|PHB": {
			"Shapechanger": castsFree(["polymorph"], 1, "rest"),
		},
		"Wizard|PHB/War|XGE": {
			"Tactical Wit": {bonuses: bonus("initiative", "int")},
			"Power Surge": {...uses("max(1, int)", "never", {short: 1}), ...flat("class / 2", null, "force")},
			"Durable Magic": {bonuses: bonus(["ac", "save"], 2, {when: "concentrating"})},
			"Deflecting Shroud": flat("class / 2", null, "force"),
		},
		"Wizard|PHB/Bladesinging|TCE": {
			"Training in War and Song (Bladesinging)": {armorProficiencies: [{light: true}], skillProficiencies: [{performance: true}], weaponProficiencies: [{choose: {fromFilter: "type=melee weapon|property=!two-handed", count: 1}}]},
			"Bladesong": {...usesOf("prof"), isSwitch: true, bonuses: bladesong, atLevel: {14: {bonuses: [...bladesong, ...bonus("damage.melee", "max(1, int)", {when: SONG, filter: "type=melee weapon"})]}}},
			"Extra Attack": extraAttack(),
			"Song of Defense": {cost: {slot: 1}, activation: "reaction", ...roll(0, 0, 5, {is: "reduction", isPerCost: true})},
		},
	},
};
