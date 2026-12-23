import {WEAPON, bonus, expertiseIn, extraAttack, flat, martialWeapons, onWeaponHit, once, perRest, roll, spentDie, uses, usesOf} from "./help.js";

const inspiration = (per, die) => uses("max(1, cha)", per, {die: `1d${die}`});
/** What spends Bardic Inspiration, and rolls its die. */
const inspired = {cost: {name: "Bardic Inspiration", amount: 1}};
const flourish = {...inspired, ...spentDie({is: "extra", filter: WEAPON})};
const mantle = amount => flat(amount, "temporary");
const psychic = count => onWeaponHit(count, 6, "psychic");

export const bard = {
	class: {
		"Bard|PHB": {
			"Bardic Inspiration": {...inspiration("long", 6), pool: ["Bardic Inspiration"], atLevel: {5: inspiration("short", 8), 10: inspiration("short", 10), 15: inspiration("short", 12), 20: {atInitiative: 1}}},
			"Jack of All Trades": {bonuses: bonus("check.other", "prof / 2")},
			"Song of Rest (d6)": {...roll(1, 6), atLevel: {9: roll(1, 8), 13: roll(1, 10), 17: roll(1, 12)}},
			"Expertise": expertiseIn(2),
		},
	},
	/** The spells of Magical Secrets are part of the number that the class knows. */
	casting: {"Bard|PHB": {counted: {10: 2, 14: 4, 18: 6}}},
	subclass: {
		"Bard|PHB/Creation|TCE": {
			"Performance of Creation": once(2),
			"Animating Performance": once(3),
		},
		"Bard|PHB/Eloquence|TCE": {
			"Silver Tongue": {isReliable: ["persuasion", "deception"]},
			"Unsettling Words": inspired,
			"Universal Speech": once(1),
			"Infectious Inspiration": usesOf("cha"),
		},
		"Bard|PHB/Glamour|XGE": {
			"Mantle of Inspiration": {...inspired, ...mantle(5), atLevel: {5: mantle(8), 10: mantle(11), 15: mantle(14)}},
			"Enthralling Performance": perRest,
			"Mantle of Majesty": once(),
			"Unbreakable Majesty": perRest,
		},
		"Bard|PHB/Lore|PHB": {
			"Bonus Proficiencies": {skillProficiencies: [{any: 3}]},
			"Cutting Words": inspired,
			"Peerless Skill": {...inspired, activation: "other"},
		},
		"Bard|PHB/Swords|XGE": {
			"Bonus Proficiencies": {armorProficiencies: [{medium: true}], weaponProficiencies: [{scimitar: true}]},
			"Blade Flourish": {parts: {"Defensive Flourish": flourish, "Slashing Flourish": flourish, "Mobile Flourish": flourish}},
			"Extra Attack": extraAttack(),
		},
		"Bard|PHB/Valor|PHB": {
			"Bonus Proficiencies": {armorProficiencies: [{medium: true, shield: true}], ...martialWeapons},
			"Extra Attack": extraAttack(),
			"Battle Magic": {bonusAttack: {note: "After casting a bard spell with an action"}},
		},
		"Bard|PHB/Whispers|XGE": {
			"Psychic Blades": {...inspired, ...psychic(2), activation: "other", atLevel: {5: psychic(3), 10: psychic(5), 15: psychic(8)}},
			"Words of Terror": perRest,
			"Mantle of Whispers": perRest,
			"Shadow Lore": once(),
		},
	},
};
