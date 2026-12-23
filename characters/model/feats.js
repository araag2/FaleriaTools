import {advantage, bonus, flat, moving, onHit, once, perRest, resistOneOf, roll, uses, usesOf, whileOn} from "./classes/help.js";

/** What feats do. The classes have their own files; what the rules mean is explained in feature-rules.js. */

const inSource = (source, rules) => Object.fromEntries(Object.entries(rules).map(([name, rule]) => [`${name}|${source}`, rule]));
const inBoth = (sources, rules) => Object.assign({}, ...sources.map(it => inSource(it, rules)));

export const fightingStyles = {
	"Archery": {bonuses: [{to: "attack.ranged", value: 2}]},
	"Defense": {bonuses: [{to: "ac", value: 1, when: "armor"}]},
	"Two-Weapon Fighting": {isOffHandFull: true},
	"Dueling": {bonuses: [{to: "damage.melee", value: 2, filter: "property=!two-handed", when: "one weapon"}]},
	"Unarmed Fighting": {unarmed: {die: 6}},
	"Interception": roll(1, 10, "prof", {is: "reduction"}),
	"Thrown Weapon Fighting": {bonuses: bonus("damage.ranged", 2, {filter: "property=thrown"})},
	"Superior Technique": {...uses(1, "short", {die: "1d6"}), pool: ["Superiority Die"], activation: "passive"},
};
/** The fighting styles that a class can pick, by source. */
export const styleOptions = inBoth(["PHB", "TCE"], fightingStyles);

/** −5 to hit for +10 damage: on for as long as the player wants. */
const allIn = (kind, filter = null) => ({isSwitch: true, lasts: "always", activation: "other", bonuses: [...bonus(`attack.${kind}`, -5, {when: "on", ...filter && {filter}}), ...bonus(`damage.${kind}`, 10, {when: "on", ...filter && {filter}})]});
const afterKill = {bonusAttack: {note: "Great Weapon Master, after a critical hit or a kill", filter: "type=melee weapon"}};
const POLEARMS = {PHB: "name=glaive;halberd;quarterstaff;spear", XPHB: "name=glaive;halberd;pike;lance;quarterstaff;spear"};
const buttEnd = source => ({attacks: [{name: "Opposite end", type: "M", dmg1: "1d4", dmgType: "B", weaponCategory: "martial", property: ["R"], isProficient: true, unit: "bonus", when: `holding ${POLEARMS[source]}`}]});
const piercer = {bonuses: bonus(["critical.melee", "critical.ranged"], 1, {filter: "damage type=piercing"})};
const treats = {...usesOf("prof"), ...flat("prof", "temporary")};
const steady = {bonuses: advantage("concentration")};
const tough = {bonuses: bonus("hp", "2 * level")};

export const feats = {
	...inSource("XPHB", fightingStyles),
	...inSource("PHB", {
		"Alert": {bonuses: bonus("initiative", 5)},
		"Dual Wielder": {bonuses: bonus("ac", 1, {when: "two weapons"})},
		"Crossbow Expert": {bonusAttack: {note: "Crossbow Expert, after attacking with a one-handed weapon", filter: "name=hand crossbow"}},
		"Great Weapon Master": {...allIn("melee", "property=heavy"), ...afterKill},
		"Healer": roll(1, 6, 4, {is: "others"}),
		"Inspiring Leader": flat("level + cha", "temporary"),
		"Lucky": uses(3, "long"),
		"Martial Adept": {...uses(1, "short", {die: "1d6"}), pool: ["Superiority Die"], activation: "passive"},
		"Medium Armor Master": {bonuses: bonus("ac.medium", 3)},
		"Mobile": {bonuses: bonus("speed", 10)},
		"Observant": {bonuses: bonus(["passive.perception", "passive.investigation"], 5)},
		"Polearm Master": buttEnd("PHB"),
		"Sharpshooter": allIn("ranged"),
		"Tough": tough,
		"War Caster": steady,
	}),
	...inSource("XPHB", {
		"Alert": {bonuses: bonus("initiative", "prof")},
		"Athlete": {bonuses: moving("climb")},
		"Boon of Combat Prowess": uses(1, "turn"),
		"Boon of Fate": {...perRest, atInitiative: 1, ...roll(2, 4)},
		"Boon of Fortitude": {bonuses: bonus("hp", 40)},
		"Boon of Recovery": {...uses(10, "long", {die: "1d10", most: 10}), asks: "dice"},
		"Boon of Speed": {bonuses: bonus("speed", 30)},
		"Charger": onHit(1, 8),
		"Chef": treats,
		"Great Weapon Master": {bonuses: bonus("damage.melee", "prof", {filter: "property=heavy"}), ...afterKill},
		"Inspiring Leader": flat("level + max(wis, cha)", "temporary"),
		"Lucky": usesOf("prof"),
		"Mage Slayer": perRest,
		"Medium Armor Master": {bonuses: bonus("ac.medium", 3)},
		"Piercer": piercer,
		"Polearm Master": buttEnd("XPHB"),
		"Speedy": {bonuses: bonus("speed", 10)},
		"Tavern Brawler": {unarmed: {die: 4}},
		"Tough": tough,
		"War Caster": steady,
		"Weapon Master": {masteries: 1},
	}),
	...inSource("TCE", {
		"Chef": treats,
		"Metamagic Adept": {...uses(2, "long"), pool: ["Sorcery Point"], activation: "passive"},
		"Piercer": piercer,
	}),
	...inSource("XGE", {
		"Dragon Hide": {bonuses: bonus("ac.base", "13 + dex", {when: "no armor"}), unarmed: {die: 4}},
		"Fade Away": perRest,
		"Orcish Fury": perRest,
		"Second Chance": {...perRest, atInitiative: 1},
		"Squat Nimbleness": {bonuses: bonus("speed", 5)},
	}),
	...inSource("FTD", {
		"Gift of the Chromatic Dragon": {parts: {"Chromatic Infusion": {...once(), isSwitch: true, bonuses: [{to: "damage", dice: "1d4", ...whileOn}]}, "Reactive Resistance": usesOf("prof")}},
		"Gift of the Gem Dragon": {parts: {"Telekinetic Reprisal": {...usesOf("prof"), ...roll(2, 8, 0, {type: "force"})}}},
		"Gift of the Metallic Dragon": {parts: {"Protective Wings": usesOf("prof")}},
	}),
	...inSource("SatO", {
		"Agent of Order": {...usesOf("prof"), ...onHit(1, 8, "force")},
		"Baleful Scion": {...usesOf("prof"), ...onHit(1, 6, "necrotic", {plus: "prof"})},
		"Planar Wanderer": resistOneOf(["acid", "cold", "fire"]),
		"Righteous Heritor": {...usesOf("prof"), ...roll(1, 10, "prof", {is: "reduction"})},
	}),
	...inSource("SCC", {
		"Strixhaven Mascot": once(2),
	}),
};
