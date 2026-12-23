import {NONMAGICAL, advantage, allBut, bonus, extraAttack, flat, moving, once, roll, uses, usesOf, whileOn} from "./help.js";

const channel = count => uses(count, "long", {short: 1});
const sacredWeapon = {isSwitch: true, bonuses: bonus("attack.melee", "max(1, cha)", whileOn)};
const athlete = {isSwitch: true, bonuses: advantage(["skill.athletics", "skill.acrobatics"], whileOn)};
const smite = roll(2, 8, "class", {is: "shared"});
/** What the oaths give at level 20: once per long rest, and more often for a spell slot of level 5 in some books. */
const finale = (rule = {}, slot = null) => ({...once(slot), isSwitch: true, ...rule});
const legend = finale({bonuses: advantage("check.cha", whileOn)}, 5);
const angel = {bonuses: moving("fly", 60, whileOn)};
const sentinel = flat("3 * class", "healing");

export const paladin = {
	class: {
		"Paladin|XPHB": {
			"Lay on Hands": {...uses("5 * class", "long", {unit: "hit points"}), asks: "healing"},
			"Weapon Mastery": {masteries: 2},
			"Paladin's Smite": {...once(), freeCast: "divine smite", activation: "passive"},
			"Channel Divinity": {...channel(2), pool: ["Channel Divinity"], activation: "passive", atLevel: {11: channel(3)}},
			"Extra Attack": extraAttack(),
			"Faithful Steed": {...once(), freeCast: "find steed", activation: "passive"},
			"Aura of Protection": {bonuses: bonus("save", "max(1, cha)")},
			"Aura of Courage": {conditionImmune: ["frightened"]},
			"Radiant Strikes": {bonuses: [{to: "damage.melee", dice: "1d8"}]},
		},
	},
	subclass: {
		"Paladin|XPHB/Ancients|PHB": {
			"Aura of Warding": {resist: ["damage of spells"]},
			"Undying Sentinel": once(),
			"Elder Champion": finale(flat(10, "healing")),
		},
		"Paladin|XPHB/Ancients|XPHB": {
			"Aura of Warding": {resist: ["necrotic", "psychic", "radiant"]},
			"Undying Sentinel": {...once(), ...sentinel},
			"Elder Champion": finale(flat(10, "healing"), 5),
		},
		"Paladin|XPHB/Conquest|XGE": {
			"Scornful Rebuke": flat("max(1, cha)", null, "psychic"),
			"Invincible Conqueror": finale({whileOn: {resist: allBut()}, bonuses: [...bonus("attacks", 3, whileOn), ...bonus("critical.from", 19, {when: "on", filter: "type=melee weapon"})]}),
		},
		"Paladin|XPHB/Crown|SCAG": {
			"Turn the Tide": roll(1, 6, "cha", {is: "healing"}),
			"Exalted Champion": finale({whileOn: {resist: NONMAGICAL}, bonuses: advantage("save.wis", whileOn)}),
		},
		"Paladin|XPHB/Devotion|PHB": {
			"Sacred Weapon": sacredWeapon,
			"Aura of Devotion": {conditionImmune: ["charmed"]},
			"Holy Nimbus": finale(flat(10, null, "radiant")),
		},
		"Paladin|XPHB/Devotion|XPHB": {
			"Sacred Weapon": sacredWeapon,
			"Aura of Devotion": {conditionImmune: ["charmed"]},
			"Holy Nimbus": finale(flat("cha + prof", null, "radiant"), 5),
		},
		"Paladin|XPHB/Glory|TCE": {
			"Peerless Athlete": athlete,
			"Inspiring Smite": smite,
			"Aura of Alacrity": {bonuses: bonus("speed", 10)},
			"Glorious Defense": usesOf("cha"),
			"Living Legend": legend,
		},
		"Paladin|XPHB/Glory|XPHB": {
			"Peerless Athlete": athlete,
			"Inspiring Smite": smite,
			"Aura of Alacrity": {bonuses: bonus("speed", 10)},
			"Glorious Defense": usesOf("cha"),
			"Living Legend": legend,
		},
		"Paladin|XPHB/Redemption|XGE": {
			"Emissary of Peace": {isSwitch: true, bonuses: bonus("skill.persuasion", 5, whileOn)},
			"Protective Spirit": roll(1, 6, "class / 2", {is: "healing"}),
			"Emissary of Redemption": {resist: allBut()},
		},
		"Paladin|XPHB/Vengeance|PHB": {
			"Avenging Angel": finale(angel),
		},
		"Paladin|XPHB/Vengeance|XPHB": {
			"Avenging Angel": finale(angel, 5),
		},
		"Paladin|XPHB/Watchers|TCE": {
			"Watcher's Will": {isSwitch: true, bonuses: advantage(["save.int", "save.wis", "save.cha"], whileOn)},
			"Aura of the Sentinel": {bonuses: bonus("initiative", "prof")},
			"Vigilant Rebuke": roll(2, 8, "cha", {type: "force"}),
			"Mortal Bulwark": finale({whileOn: {truesight: 120}}, 5),
		},
	},
};
