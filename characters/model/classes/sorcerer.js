import {bonus, language, uses} from "./help.js";

export const POINTS = "Sorcery Point";
const points = more => uses("'Sorcery Points'", "long", more);

export const sorcerer = {
	class: {
		"Sorcerer|PHB": {
			"Font of Magic": {...points(), pool: [POINTS], activation: "bonus", gives: "slots", atLevel: {20: points({short: 4})}},
		},
	},
	/** In Faleria, sorcerers cast with their points by default. */
	casting: {"Sorcerer|PHB": {isWithPoints: true}},
	subclass: {
		"Sorcerer|PHB/Clockwork Soul|TCE": {
			"Restore Balance": uses("prof", "long"),
		},
		"Sorcerer|PHB/Divine Soul|XGE": {
			"Favored by the Gods": uses(1, "short", {die: "2d4"}),
		},
		"Sorcerer|PHB/Draconic|PHB": {
			"Dragon Ancestor": language("draconic"),
			"Draconic Resilience": {bonuses: [...bonus("hp", "class"), ...bonus("ac.base", "13 + dex", {when: "no armor"})]},
		},
		"Sorcerer|PHB/Shadow|XGE": {
			"Eyes of the Dark": {darkvision: 120},
			"Strength of the Grave": uses(1, "long"),
		},
		"Sorcerer|PHB/Storm|XGE": {
			"Wind Speaker": language("primordial"),
		},
		"Sorcerer|PHB/Wild|PHB": {
			"Tides of Chaos": uses(1, "long"),
		},
	},
};
