import {PHYSICAL, bonus, flat, language, moving, onHit, once, perRest, roll, uses, usesOf, whileOn} from "./help.js";

const beast = (rating, more = {}) => ({form: {rating, temporary: "class", hours: "class / 2", ...more}});
const WILD_SHAPE = {name: "Wild Shape", amount: 1};
const halo = die => roll(1, die, 0, {type: "necrotic"});
const aid = count => roll(count, 6);

/**
 * The constellations of the Starry Form: turning one on takes the use of Wild Shape. From level 10 on they can take each other's place.
 * At level 14, all of them give resistances.
 */
const constellation = ({rule, better}) => ({
	isSwitch: true,
	group: "starry form",
	cost: WILD_SHAPE,
	activation: "bonus",
	...rule,
	atLevel: {10: {swapsFreely: true, ...better}, 14: {whileOn: {resist: PHYSICAL}}},
});
const archer = dice => ({attacks: [{name: "Luminous arrow", type: "R", range: "60", dmg1: dice, dmgType: "R", abilities: ["wis"], unit: "bonus", isProficient: true, when: "on"}]});
const chalice = count => roll(count, 8, "wis", {is: "healing"});
const starryForm = {
	cost: null,
	activation: "passive",
	parts: {
		"Archer": constellation({rule: archer("1d8"), better: archer("2d8")}),
		"Chalice": constellation({rule: chalice(1), better: chalice(2)}),
		"Dragon": constellation({rule: {isReliable: ["concentration", "arcana", "history", "investigation", "nature", "religion", "animal handling", "insight", "medicine", "perception", "survival"]}, better: {bonuses: moving("fly", 20, whileOn)}}),
	},
};

export const druid = {
	class: {
		"Druid|XPHB": {
			"Druidic": language("druidic"),
			"Wild Companion": {cost: WILD_SHAPE},
			"Wild Shape": {...uses("'Wild Shape'", "long", {short: 1}), pool: ["Wild Shape"], activation: "bonus", ...beast(0.25), atLevel: {4: beast(0.5), 5: {again: {slot: 1}}, 8: beast(1, {canFly: true}), 20: {atInitiative: 1}}},
		},
	},
	subclass: {
		"Druid|XPHB/Dreams|XGE": {
			"Balm of the Summer Court": {...uses("class", "long", {die: "1d6", most: "max(1, class / 2)"}), asks: "dice"},
			"Hidden Paths": usesOf("wis"),
			"Walker in Dreams": once(),
		},
		"Druid|XPHB/Land|PHB": {
			"Natural Recovery": {...once(), activation: "other", recover: {levels: "(class + 1) / 2"}},
			"Nature's Ward": {immune: ["poison"], conditionImmune: ["poisoned"]},
		},
		"Druid|XPHB/Land|XPHB": {
			"Land's Aid": {cost: WILD_SHAPE, ...aid(2), atLevel: {10: aid(3), 14: aid(4)}},
			"Natural Recovery": {...once(), activation: "other", recover: {levels: "(class + 1) / 2"}},
			"Nature's Ward": {conditionImmune: ["poisoned"], element: {key: "land", by: "spells/which", values: {"Arid Land": "fire", "Polar Land": "cold", "Temperate Land": "lightning", "Tropical Land": "poison"}}, resist: ["$land"]},
		},
		"Druid|XPHB/Moon|PHB": {
			"Combat Wild Shape": {cost: {slot: 1}, activation: "bonus", ...roll(1, 8, 0, {is: "healing", isPerCost: true})},
			"Circle Forms": {formMore: {rating: 1}, atLevel: {6: {formMore: {rating: "class / 3"}}}},
		},
		"Druid|XPHB/Moon|XPHB": {
			"Circle Forms": {formMore: {rating: "class / 3", temporary: "3 * class", ac: "13 + wis"}},
			"Improved Circle Forms": {bonuses: bonus("save.con", "wis", {when: "form"})},
			"Moonlight Step": {...usesOf("wis"), again: {slot: 2}},
			"Lunar Form": onHit(2, 10, "radiant", {when: "form"}),
		},
		"Druid|XPHB/Sea|XPHB": {
			"Wrath of the Sea": {
				isSwitch: true,
				cost: WILD_SHAPE,
				...roll("max(1, wis)", 6, 0, {type: "cold"}),
				atLevel: {10: {bonuses: moving("fly", "speed", whileOn), whileOn: {resist: ["cold", "lightning", "thunder"]}}},
			},
			"Aquatic Affinity": {bonuses: moving("swim")},
		},
		"Druid|XPHB/Shepherd|XGE": {
			"Speech of the Woods": language("sylvan"),
			"Spirit Totem": {...perRest, parts: {"Bear Spirit": flat("5 + class", "temporary"), "Unicorn Spirit": flat("class", "others")}},
			"Faithful Summons": once(),
		},
		"Druid|XPHB/Spores|TCE": {
			"Halo of Spores": {...halo(4), atLevel: {6: halo(6), 10: halo(8), 14: halo(10)}},
			"Symbiotic Entity": {isSwitch: true, ...flat("4 * class", "temporary"), bonuses: [{to: "damage.melee", dice: "1d6", filter: "type=melee weapon", when: "on"}]},
			"Fungal Infestation": usesOf("wis"),
			"Fungal Body": {conditionImmune: ["blinded", "deafened", "frightened", "poisoned"]},
		},
		"Druid|XPHB/Stars|TCE": {
			"Star Map": {...usesOf("prof"), freeCast: "guiding bolt", activation: "passive"},
			"Starry Form": starryForm,
			"Cosmic Omen": {...usesOf("prof"), ...roll(1, 6)},
		},
		"Druid|XPHB/Stars|XPHB": {
			"Star Map": {...usesOf("wis"), freeCast: "guiding bolt", activation: "passive"},
			"Starry Form": starryForm,
			"Cosmic Omen": {...usesOf("wis"), ...roll(1, 6)},
		},
		"Druid|XPHB/Wildfire|TCE": {
			"Summon Wildfire Spirit": roll(2, 6, 0, {type: "fire"}),
			"Enhanced Bond": {bonuses: [{to: "spell.damage", dice: "1d8", filter: "damage type=fire", when: "with wildfire spirit"}, {to: "spell.healing", dice: "1d8", when: "with wildfire spirit"}]},
			"Cauterizing Flames": {...usesOf("prof"), ...roll(2, 10, "wis")},
			"Blazing Revival": {...once(), ...flat("hp / 2", "healing")},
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
