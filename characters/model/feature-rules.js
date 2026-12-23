/**
 * What features do to a character's numbers, where the books only say it in words. See bonuses.js for bonuses and uses.
 * Proficiencies, expertise, resistances, senses and spells are written as in the books ("skillProficiencies", "expertise", "darkvision").
 *   isSwitch   the feature can be on or off, such as Rage; bonuses with `when: "on"` count while it is on
 *   weapons    {abilities, die, filter, when}: other abilities or damage for weapons
 *   unarmed    {abilities, die, when}: a better unarmed strike
 *   isOffHandFull   the ability modifier also counts for the damage of the off hand
 *   masteries  how many kinds of weapons the character has mastered
 *   whileOn    what else it gives while it is on, such as resistances
 *   atLevel    {5: {...}}: what replaces the above from a level of the class on
 * The entries of the custom books have the same in `foundryFlags.faleria`, which the Faleria Editor writes.
 */

const uses = (max, per, more = {}) => ({uses: {max, per, ...more}});
const heavyArmor = {armorProficiencies: [{heavy: true}]};
const skillOf = (from, count = 1) => ({skillProficiencies: [{choose: {from, count}}]});
const language = name => ({languageProficiencies: [{[name]: true}]});
const ONE_HANDED = "property=!two-handed";

const fightingStyles = {
	"Archery": {bonuses: [{to: "attack.ranged", value: 2}]},
	"Defense": {bonuses: [{to: "ac", value: 1, when: "armor"}]},
	"Two-Weapon Fighting": {isOffHandFull: true},
	"Dueling": {bonuses: [{to: "damage.melee", value: 2, filter: ONE_HANDED}]},
	"Unarmed Fighting": {unarmed: {die: 6}},
};
const inSource = (source, rules) => Object.fromEntries(Object.entries(rules).map(([name, rule]) => [`${name}|${source}`, rule]));

export const featureRules = {
	/** By class, then by the name of the feature. */
	class: {
		"Barbarian|PHB": {
			"Rage": {
				...uses("'Rages'", "long"),
				isSwitch: true,
				whileOn: {resist: ["bludgeoning", "piercing", "slashing"]},
				bonuses: [{to: "damage.melee.str", value: "'Rage Damage'", when: ["on", "no heavy armor"]}],
			},
			"Unarmored Defense": {bonuses: [{to: "ac.base", value: "10 + dex + con", when: "no armor"}]},
		},
		"Bard|PHB": {
			"Bardic Inspiration": {
				...uses("max(1, cha)", "long", {die: "1d6"}),
				atLevel: {5: uses("max(1, cha)", "short", {die: "1d8"}), 10: uses("max(1, cha)", "short", {die: "1d10"}), 15: uses("max(1, cha)", "short", {die: "1d12"})},
			},
		},
		"Druid|XPHB": {
			"Druidic": language("druidic"),
		},
		"Fighter|PHB": {
			"Second Wind": uses(1, "short"),
		},
		"Monk|XPHB": {
			"Martial Arts": {
				unarmed: {die: "'Martial Arts'", abilities: ["dex"], when: ["no armor", "no shield"]},
				weapons: {die: "'Martial Arts'", abilities: ["dex"], when: ["no armor", "no shield"], filter: ["type=simple weapon|type=melee weapon", "type=martial weapon|type=melee weapon|property=light"]},
			},
			"Unarmored Defense": {bonuses: [{to: "ac.base", value: "10 + dex + wis", when: ["no armor", "no shield"]}]},
		},
		"Paladin|XPHB": {
			"Lay on Hands": uses("5 * class", "long", {unit: "hit points"}),
			"Weapon Mastery": {masteries: 2},
		},
		"Ranger|XPHB": {
			"Favored Enemy": uses("'Favored Enemy'", "long"),
			"Weapon Mastery": {masteries: 2},
		},
		"Rogue|PHB": {
			"Expertise": {expertise: [{choose: {from: ["anyProficientSkill", "thieves' tools"], count: 2}}]},
			"Thieves' Cant": language("thieves' cant"),
		},
		"Wizard|PHB": {
			"Arcane Recovery": uses(1, "long"),
		},
	},
	/** By "class/subclass", then by the name of the feature. */
	subclass: {
		"Cleric|PHB/Forge|XGE": {
			"Bonus Proficiency": {...heavyArmor, toolProficiencies: [{"smith's tools": true}]},
			"Blessing of the Forge": uses(1, "long"),
		},
		"Cleric|PHB/Arcana|SCAG": {
			"Arcane Initiate": {skillProficiencies: [{arcana: true}]},
		},
		"Cleric|PHB/Grave|XGE": {
			"Eyes of the Grave": uses("max(1, wis)", "long"),
		},
		"Cleric|PHB/Knowledge|PHB": {
			"Blessings of Knowledge": {languageProficiencies: [{any: 2}], expertise: [{choose: {from: ["arcana", "history", "nature", "religion"], count: 2}}]},
		},
		"Cleric|PHB/Life|PHB": {
			"Bonus Proficiency": heavyArmor,
		},
		"Cleric|PHB/Light|PHB": {
			"Warding Flare": uses("max(1, wis)", "long"),
		},
		"Cleric|PHB/Nature|PHB": {
			"Acolyte of Nature": skillOf(["animal handling", "nature", "survival"]),
			"Bonus Proficiency": heavyArmor,
		},
		"Cleric|PHB/Order|TCE": {
			"Bonus Proficiencies": {...heavyArmor, ...skillOf(["intimidation", "persuasion"])},
		},
		"Cleric|PHB/Peace|TCE": {
			"Implement of Peace": skillOf(["insight", "performance", "persuasion"]),
			"Emboldening Bond": uses("prof", "long"),
		},
		"Cleric|PHB/Tempest|PHB": {
			"Bonus Proficiencies": {...heavyArmor, weaponProficiencies: [{martial: true}]},
			"Wrath of the Storm": uses("max(1, wis)", "long"),
		},
		"Cleric|PHB/Twilight|TCE": {
			"Bonus Proficiencies": {...heavyArmor, weaponProficiencies: [{martial: true}]},
			"Eyes of Night": {darkvision: 300},
		},
		"Cleric|PHB/War|PHB": {
			"Bonus Proficiencies": {...heavyArmor, weaponProficiencies: [{martial: true}]},
			"War Priest": uses("max(1, wis)", "long"),
		},
		"Sorcerer|PHB/Clockwork Soul|TCE": {
			"Restore Balance": uses("prof", "long"),
		},
		"Sorcerer|PHB/Divine Soul|XGE": {
			"Favored by the Gods": uses(1, "short", {die: "2d4"}),
		},
		"Sorcerer|PHB/Draconic|PHB": {
			"Dragon Ancestor": language("draconic"),
			"Draconic Resilience": {bonuses: [{to: "hp", value: "class"}, {to: "ac.base", value: "13 + dex", when: "no armor"}]},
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
		"Warlock|PHB/Archfey|PHB": {
			"Fey Presence": uses(1, "short"),
		},
		"Warlock|PHB/Celestial|XGE": {
			"Healing Light": uses("1 + class", "long", {die: "1d6"}),
		},
		"Warlock|PHB/Fathomless|TCE": {
			"Tentacle of the Deeps": uses("prof", "long"),
			"Gift of the Sea": {bonuses: [{to: "speed.swim", value: 40}]},
		},
		"Warlock|PHB/Genie|TCE": {
			"Genie's Vessel": uses(1, "long"),
		},
		"Warlock|PHB/Hexblade|XGE": {
			"Hexblade's Curse": uses(1, "short"),
			"Hex Warrior": {armorProficiencies: [{medium: true, shield: true}], weaponProficiencies: [{martial: true}], weapons: {abilities: ["cha"], filter: ONE_HANDED}},
		},
	},
	feat: {
		...inSource("XPHB", fightingStyles),
	},
	optionalfeature: {
		...inSource("PHB", fightingStyles),
		...inSource("TCE", fightingStyles),
	},
	/** What is picked inside a feature, by "feature/option". */
	option: {
		"Primal Order/Magician": {additionalSpells: [{known: {_: [{choose: "level=0|class=Druid"}]}}], bonuses: [{to: "skill.arcana", value: "max(1, wis)"}, {to: "skill.nature", value: "max(1, wis)"}]},
		"Primal Order/Warden": {weaponProficiencies: [{martial: true}], armorProficiencies: [{medium: true}]},
	},
};

/** The rules of a feature at a level of its class. */
export function rulesAt (rules, level) {
	if (!rules?.atLevel) return rules;
	const {atLevel, ...out} = rules;
	for (const [from, more] of Object.entries(atLevel)) if (Number(from) <= level) Object.assign(out, more);
	return out;
}
