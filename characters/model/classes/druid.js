import {bonus, language, onHit, uses} from "./help.js";

const beast = (rating, more = {}) => ({form: {rating, temporary: "class", hours: "class / 2", ...more}});

export const druid = {
	class: {
		"Druid|XPHB": {
			"Druidic": language("druidic"),
			"Wild Companion": {cost: {name: "Wild Shape", amount: 1}},
			"Wild Shape": {...uses("'Wild Shape'", "long", {short: 1}), pool: ["Wild Shape"], activation: "bonus", ...beast(0.25), atLevel: {4: beast(0.5), 8: beast(1, {canFly: true})}},
		},
	},
	subclass: {
		"Druid|XPHB/Moon|PHB": {
			"Circle Forms": {formMore: {rating: 1}, atLevel: {6: {formMore: {rating: "class / 3"}}}},
		},
		"Druid|XPHB/Moon|XPHB": {
			"Circle Forms": {formMore: {rating: "class / 3", temporary: "3 * class", ac: "13 + wis"}},
			"Improved Circle Forms": {bonuses: bonus("save.con", "wis", {when: "form"})},
		},
	},
	/** What is picked inside a feature, by "feature/option". */
	option: {
		"Primal Order/Magician": {additionalSpells: [{known: {_: [{choose: "level=0|class=Druid"}]}}], bonuses: bonus(["skill.arcana", "skill.nature"], "max(1, wis)")},
		"Primal Order/Warden": {weaponProficiencies: [{martial: true}], armorProficiencies: [{medium: true}]},
		"Elemental Fury/Potent Spellcasting": {bonuses: bonus("spell.damage", "wis", {filter: "level=0"})},
		"Elemental Fury/Primal Strike": {...onHit(1, 8), atLevel: {15: onHit(2, 8)}},
	},
};
