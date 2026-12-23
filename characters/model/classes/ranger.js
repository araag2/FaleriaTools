import {bonus, expertiseIn, extraAttack, roll, uses} from "./help.js";

export const ranger = {
	class: {
		"Ranger|XPHB": {
			"Favored Enemy": {...uses("'Favored Enemy'", "long"), freeCast: "hunter's mark", activation: "passive"},
			"Weapon Mastery": {masteries: 2},
			"Deft Explorer": {...expertiseIn(1), languageProficiencies: [{any: 2}]},
			"Extra Attack": extraAttack(),
			"Roving": {bonuses: [...bonus("speed", 10, {when: "no heavy armor"}), ...bonus(["speed.climb", "speed.swim"], "speed")]},
			"Expertise": expertiseIn(2),
			"Tireless": {...uses("max(1, wis)", "long"), ...roll(1, 8, "wis", {is: "temporary"})},
			"Nature's Veil": uses("max(1, wis)", "long"),
			"Feral Senses": {blindsight: 30},
		},
	},
};
