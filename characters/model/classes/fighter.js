import {WEAPON, advantage, bonus, extraAttack, flat, language, moving, onHit, onWeaponHit, once, perRest, psionicPower, roll, skillOf, spentDie, tools, uses, usesOf, whileOn} from "./help.js";

const superiority = (count, die) => uses(count, "short", {die: `1d${die}`});
const PSIONIC = "Psionic Energy Die"; // also the name in the books
const giant = die => onHit(1, die, null, {when: "on"});
const spirit = amount => flat(amount, "temporary");

/** Maneuvers roll the die that they spend. Most add it to the damage of a hit. */
const strike = spentDie({is: "extra", filter: WEAPON});
const strikes = ["Brace", "Disarming Attack", "Distracting Strike", "Feinting Attack", "Goading Attack", "Lunging Attack", "Maneuvering Attack", "Menacing Attack", "Pushing Attack", "Quick Toss", "Riposte", "Trip Attack"];
const inBoth = rules => Object.fromEntries(Object.entries(rules).flatMap(([name, rule]) => ["PHB", "TCE", "XPHB"].map(source => [`${name}|${source}`, rule])));
const maneuvers = {
	...inBoth(Object.fromEntries(strikes.map(it => [it, strike]))),
	"Parry|PHB": spentDie({is: "reduction", plus: "dex"}),
	"Parry|XPHB": spentDie({is: "reduction", plus: "max(str, dex)"}),
	"Rally|PHB": spentDie({plus: "cha"}),
	"Rally|XPHB": spentDie({plus: "class / 2"}),
};
/** The dice of the arrows double at level 18. */
const arrow = (count, type) => {
	const at = by => onHit(count * by, 6, type, {filter: "name=shortbow;longbow"});
	return {...at(1), atLevel: {18: at(2)}};
};
const arrows = {
	"Beguiling Arrow|XGE": arrow(2, "psychic"),
	"Bursting Arrow|XGE": arrow(2, "force"),
	"Enfeebling Arrow|XGE": arrow(2, "necrotic"),
	"Grasping Arrow|XGE": arrow(2, "poison"),
	"Piercing Arrow|XGE": arrow(1, "piercing"),
	"Seeking Arrow|XGE": arrow(1, "force"),
	"Shadow Arrow|XGE": arrow(2, "psychic"),
};
/** Runes help all the time, and can be invoked once per rest, or twice from level 15 on. */
const rune = rule => ({...perRest, ...rule, atLevel: {15: uses(2, "short")}});
const runes = {
	"Cloud Rune|TCE": rune({bonuses: advantage(["skill.sleight of hand", "skill.deception"])}),
	"Fire Rune|TCE": rune(onWeaponHit(2, 6, "fire")),
	"Frost Rune|TCE": rune({isSwitch: true, bonuses: [...advantage(["skill.animal handling", "skill.intimidation"]), ...bonus(["check.str", "save.str", "check.con", "save.con"], 2, whileOn)]}),
	"Hill Rune|TCE": rune({isSwitch: true, resist: ["poison"], whileOn: {resist: ["bludgeoning", "piercing", "slashing"]}}),
	"Stone Rune|TCE": rune({bonuses: advantage("skill.insight")}),
	"Storm Rune|TCE": rune({bonuses: advantage("skill.arcana")}),
};

export const fighter = {
	class: {
		"Fighter|PHB": {
			"Second Wind": {...perRest, ...roll(1, 10, "class", {is: "healing"})},
			"Action Surge": {...perRest, gives: "action", atLevel: {17: uses(2, "short")}},
			"Extra Attack": {...extraAttack(), atLevel: {11: extraAttack(3), 20: extraAttack(4)}},
			"Indomitable": {...once(), atLevel: {13: uses(2, "long"), 17: uses(3, "long")}},
		},
	},
	casting: {
		/** `schools` are those of its list, and `free` how many spells can be of any. */
		"Fighter|PHB/Eldritch Knight|PHB": {schools: ["A", "V"], free: {3: 1, 8: 2, 14: 3, 20: 4}},
	},
	optionalfeature: {...maneuvers, ...arrows, ...runes},
	subclass: {
		"Fighter|PHB/Arcane Archer|XGE": {
			"Arcane Archer Lore": skillOf(["arcana", "nature"]),
			"Arcane Shot": {...uses(2, "short"), pool: ["Arcane Shot"], activation: "passive", atLevel: {15: {atInitiative: 1}}},
		},
		"Fighter|PHB/Battle Master|PHB": {
			"Combat Superiority": {...superiority(4, 8), pool: ["Superiority Die"], activation: "passive", atLevel: {7: superiority(5, 8), 10: superiority(5, 10), 15: {...superiority(6, 10), atInitiative: 1}, 18: superiority(6, 12)}},
			"Student of War": {toolProficiencies: [{anyArtisansTool: 1}]},
		},
		"Fighter|PHB/Cavalier|XGE": {
			"Bonus Proficiency": skillOf(["animal handling", "history", "insight", "performance", "persuasion"]),
			"Unwavering Mark": {...usesOf("str"), ...onHit(0, 0, null, {plus: "class / 2", filter: "type=melee weapon"})},
			"Warding Maneuver": {...usesOf("con"), ...roll(1, 8)},
		},
		"Fighter|PHB/Champion|PHB": {
			"Improved Critical": {bonuses: [{to: "critical.from", value: 19}]},
			"Remarkable Athlete": {bonuses: bonus(["check.other.str", "check.other.dex", "check.other.con"], "(prof + 1) / 2")},
			"Superior Critical": {bonuses: [{to: "critical.from", value: 18}]},
			"Survivor": flat("max(0, 5 + con)", "healing"),
		},
		"Fighter|PHB/Eldritch Knight|PHB": {
			"Weapon Bond": {marks: {id: "bond", label: "Bonded weapon", count: 2}},
			"War Magic": {bonusAttack: {note: "After casting a cantrip with your action"}, atLevel: {18: {bonusAttack: {note: "After casting a spell with your action"}}}},
		},
		"Fighter|PHB/Psi Warrior|TCE": {
			"Psionic Power": {...psionicPower,
				parts: {
					"Protective Field": spentDie({plus: "int", is: "reduction"}),
					"Psionic Strike": spentDie({plus: "int", is: "extra", type: "force", filter: WEAPON}),
					"Telekinetic Movement": {...perRest, again: {name: PSIONIC, amount: 1}},
				}},
			"Telekinetic Adept": {parts: {"Psi-Powered Leap": {...perRest, again: {name: PSIONIC, amount: 1}, isSwitch: true, lasts: "turn", bonuses: moving("fly", "2 * speed", whileOn)}}},
			"Guarded Mind": {resist: ["psychic"]},
			"Bulwark of Force": once(PSIONIC),
			"Telekinetic Master": {bonusAttack: {note: "While you concentrate on Telekinesis", when: "concentrating"}},
		},
		"Fighter|PHB/Purple Dragon Knight (Banneret)|SCAG": {
			"Rallying Cry": flat("class", "others"),
			"Royal Envoy": {skillProficiencies: [{persuasion: true}], expertise: [{persuasion: true}]},
		},
		"Fighter|PHB/Rune Knight|TCE": {
			"Bonus Proficiencies": {...tools("smith's tools"), ...language("giant")},
			"Giant's Might": {...usesOf("prof"), isSwitch: true, bonuses: advantage(["check.str", "save.str"], whileOn), ...giant(6), atLevel: {10: giant(8), 18: giant(10)}},
			"Runic Shield": usesOf("prof"),
		},
		"Fighter|PHB/Samurai|XGE": {
			"Bonus Proficiency": skillOf(["history", "insight", "performance", "persuasion"]),
			"Fighting Spirit": {...uses(3, "long"), isSwitch: true, lasts: "turn", bonuses: advantage("attack", whileOn), ...spirit(5), atLevel: {10: {...spirit(10), atInitiative: 1}, 15: spirit(15)}},
			"Elegant Courtier": {savingThrowProficiencies: [{wis: true}], bonuses: bonus("skill.persuasion", "wis")},
			"Strength before Death": once(),
		},
	},
};
