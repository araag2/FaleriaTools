import {advantage, bonus, extraAttack, uses} from "./help.js";

const SONG = ["on", "no shield", "light or no armor"];
const bladesong = [...bonus("ac", "max(1, int)", {when: SONG}), ...bonus("speed", 10, {when: SONG}), ...advantage("skill.acrobatics", {when: SONG}), ...bonus("concentration", "max(1, int)", {when: SONG})];

export const wizard = {
	class: {
		"Wizard|PHB": {
			"Arcane Recovery": {...uses(1, "long"), activation: "other", recover: {levels: "(class + 1) / 2"}},
			/** Spells from the spellbook, and how they can be cast. */
			"Spell Mastery": {activation: "passive", masters: [{key: "1", label: "Spell Mastery, 1st level", level: 1, count: 1, use: {will: true}}, {key: "2", label: "Spell Mastery, 2nd level", level: 2, count: 1, use: {will: true}}]},
			"Signature Spells": {activation: "passive", masters: [{key: "signature", label: "Signature Spells", level: 3, count: 2, use: {max: "1", per: "short"}}]},
		},
	},
	subclass: {
		"Wizard|PHB/Bladesinging|TCE": {
			"Training in War and Song (Bladesinging)": {armorProficiencies: [{light: true}], skillProficiencies: [{performance: true}], weaponProficiencies: [{choose: {fromFilter: "type=melee weapon|property=!two-handed", count: 1}}]},
			"Bladesong": {...uses("prof", "long"), isSwitch: true, bonuses: bladesong, atLevel: {14: {bonuses: [...bladesong, ...bonus("damage.melee", "max(1, int)", {when: SONG, filter: "type=melee weapon"})]}}},
			"Extra Attack": extraAttack(),
		},
	},
};
