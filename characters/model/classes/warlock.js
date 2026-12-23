import {bonus, martialWeapons, ONE_HANDED, onHit, uses} from "./help.js";

/** The hex weapon, and with the Pact of the Blade also every pact weapon. */
const HEX = "mark=hex;pact";
const agonizing = {bonuses: bonus("spell.damage", "cha", {filter: "name=eldritch blast"})};
const PACT_OF_THE_BLADE = {marks: {id: "pact", label: "Pact weapon", count: 1, filter: "type=melee weapon", isAutomatic: true}, weaponProficiencies: [{all: {fromFilter: "mark=pact"}}]};
const thirsting = count => ({bonuses: bonus("attacks", count, {filter: "mark=pact"})});

export const warlock = {
	class: {
		"Warlock|PHB": {
			"Mystic Arcanum (6th level)": {activation: "passive"},
			"Eldritch Master": {...uses(1, "long"), gives: "pact"},
		},
	},
	optionalfeature: {
		"Pact of the Blade|PHB": PACT_OF_THE_BLADE,
		"Pact of the Talisman|TCE": uses("prof", "long", {die: "1d4"}),
		"Pact of the Blade|XPHB": {...PACT_OF_THE_BLADE, weapons: {abilities: ["cha"], filter: "mark=pact"}},
		"Agonizing Blast|PHB": agonizing,
		"Agonizing Blast|XPHB": agonizing,
		"Devil's Sight|PHB": {darkvision: 120},
		"Devil's Sight|XPHB": {darkvision: 120},
		"Improved Pact Weapon|XGE": {marks: {id: "pact", filter: ["type=melee weapon", "name=shortbow;longbow;light crossbow;heavy crossbow"]}, bonuses: bonus(["attack", "damage"], 1, {filter: "mark=pact|miscellaneous=!bonus"})},
		"Thirsting Blade|PHB": thirsting(2),
		"Thirsting Blade|XPHB": thirsting(2),
		"Devouring Blade|XPHB": thirsting(3),
		"Lifedrinker|PHB": {bonuses: bonus("damage", "max(1, cha)", {filter: "mark=pact"})},
		"Lifedrinker|XPHB": onHit(1, 6, "necrotic", {filter: "mark=pact"}),
		"Gift of the Depths|XGE": {bonuses: bonus("speed.swim", "speed")},
		"Gift of the Depths|XPHB": {bonuses: bonus("speed.swim", "speed")},
		"Protection of the Talisman|TCE": uses("prof", "long", {die: "1d4"}),
		"Bond of the Talisman|TCE": uses("prof", "long"),
		"Witch Sight|XPHB": {truesight: 30},
	},
	subclass: {
		"Warlock|PHB/Archfey|PHB": {
			"Fey Presence": uses(1, "short"),
		},
		"Warlock|PHB/Celestial|XGE": {
			"Healing Light": uses("1 + class", "long", {die: "1d6"}),
		},
		"Warlock|PHB/Fathomless|TCE": {
			"Tentacle of the Deeps": uses("prof", "long"),
			"Gift of the Sea": {bonuses: bonus("speed.swim", 40)},
		},
		"Warlock|PHB/Genie|TCE": {
			"Genie's Vessel": uses(1, "long"),
		},
		"Warlock|PHB/Hexblade|XGE": {
			"Hexblade's Curse": {...uses(1, "short"), isSwitch: true, bonuses: [...bonus("damage", "prof", {when: "on"}), {to: "critical.from", value: 19, when: "on"}]},
			"Hex Warrior": {
				armorProficiencies: [{medium: true, shield: true}],
				...martialWeapons,
				marks: {id: "hex", label: "Hex weapon", count: 1, filter: ONE_HANDED, isAutomatic: true},
				weapons: {abilities: ["cha"], filter: HEX},
			},
			"Accursed Specter": uses(1, "long"),
		},
	},
};
