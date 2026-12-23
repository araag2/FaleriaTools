import {bonus, extraAttack, uses} from "./help.js";

const channel = count => uses(count, "long", {short: 1});
const sacredWeapon = {isSwitch: true, bonuses: bonus("attack.melee", "max(1, cha)", {when: "on"})};

export const paladin = {
	class: {
		"Paladin|XPHB": {
			"Lay on Hands": {...uses("5 * class", "long", {unit: "hit points"}), asks: "healing"},
			"Weapon Mastery": {masteries: 2},
			"Paladin's Smite": {...uses(1, "long"), freeCast: "divine smite", activation: "passive"},
			"Channel Divinity": {...channel(2), pool: ["Channel Divinity"], activation: "passive", atLevel: {11: channel(3)}},
			"Extra Attack": extraAttack(),
			"Faithful Steed": {...uses(1, "long"), freeCast: "find steed", activation: "passive"},
			"Aura of Protection": {bonuses: bonus("save", "max(1, cha)")},
			"Aura of Courage": {conditionImmune: ["frightened"]},
			"Radiant Strikes": {bonuses: [{to: "damage.melee", dice: "1d8"}]},
		},
	},
	subclass: {
		"Paladin|XPHB/Devotion|PHB": {"Sacred Weapon": sacredWeapon},
		"Paladin|XPHB/Devotion|XPHB": {"Sacred Weapon": sacredWeapon},
	},
};
