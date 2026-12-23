import {extraAttack, psionicPower, roll, uses} from "./help.js";

const superiority = (count, die) => uses(count, "short", {die: `1d${die}`});

export const fighter = {
	class: {
		"Fighter|PHB": {
			"Second Wind": {...uses(1, "short"), ...roll(1, 10, "class", {is: "healing"})},
			"Action Surge": {...uses(1, "short"), gives: "action", atLevel: {17: uses(2, "short")}},
			"Extra Attack": {...extraAttack(), atLevel: {11: extraAttack(3), 20: extraAttack(4)}},
			"Indomitable": {...uses(1, "long"), atLevel: {13: uses(2, "long"), 17: uses(3, "long")}},
		},
	},
	casting: {
		/** `schools` are those of its list, and `free` how many spells can be of any. */
		"Fighter|PHB/Eldritch Knight|PHB": {schools: ["A", "V"], free: {3: 1, 8: 2, 14: 3, 20: 4}},
	},
	subclass: {
		"Fighter|PHB/Arcane Archer|XGE": {
			"Arcane Shot": {...uses(2, "short"), pool: ["Arcane Shot"], activation: "passive"},
		},
		"Fighter|PHB/Battle Master|PHB": {
			"Combat Superiority": {...superiority(4, 8), pool: ["Superiority Die"], activation: "passive", atLevel: {7: superiority(5, 8), 10: superiority(5, 10), 15: superiority(6, 10), 18: superiority(6, 12)}},
		},
		"Fighter|PHB/Champion|PHB": {
			"Improved Critical": {bonuses: [{to: "critical.from", value: 19}]},
			"Superior Critical": {bonuses: [{to: "critical.from", value: 18}]},
		},
		"Fighter|PHB/Psi Warrior|TCE": {
			"Psionic Power": psionicPower,
		},
		"Fighter|PHB/Eldritch Knight|PHB": {
			"Weapon Bond": {marks: {id: "bond", label: "Bonded weapon", count: 2}},
			"War Magic": {bonusAttack: {note: "After casting a cantrip with your action"}, atLevel: {18: {bonusAttack: {note: "After casting a spell with your action"}}}},
		},
	},
};
