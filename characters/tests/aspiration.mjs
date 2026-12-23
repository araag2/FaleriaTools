/** An Aspiration and its feats, as the Faleria Editor stores them, in a book of their own: the real ones can change without breaking a test. */
export const YOUNG_ADVENTURER = {
	name: "Young Adventurer",
	source: "TEST",
	optionType: ["Aspiration"],
	entries: ["Written by the editor."],
	foundryFlags: {
		faleria: {
			aspiration: {
				hd: {number: 1, faces: 6},
				savingThrowProficiencies: [{choose: {from: ["str", "dex"]}}],
				skillProficiencies: [{choose: {from: ["athletics", "acrobatics"], count: 1}}],
				startingEquipment: [{_: [{item: "common clothes|PHB"}, {item: "rations (1 day)|PHB", quantity: 2}, {item: "waterskin|PHB"}, {special: "trinket"}, {value: 500}]}],
				features: [{name: "Young Blood", entries: ["Only at level 0, you gain a +1 bonus to your hit point maximum and your unarmed strikes deal {@damage 1d4} bludgeoning damage plus your Strength or Dexterity modifier."]}],
				keeps: [{name: "From Whence You Came", entries: ["Upon reaching level 1, you may choose a feat."]}],
				feats: ["Athlete (Aspiration)|TEST", "Tavern Brawler (Aspiration)|TEST"],
			},
			bonuses: [{to: "hp", value: 1}],
			unarmed: {die: 4, abilities: ["dex"]},
		},
	},
};
export const FEATS = [
	{name: "Athlete (Aspiration)", source: "TEST", entries: [{type: "list", items: ["When you are prone, standing up uses only 1.5 meters of your movement.", "Climbing doesn't cost you extra movement.", "You can make a running long jump or a running high jump after moving only 1.5 meters, rather than 3."]}]},
	{name: "Tavern Brawler (Aspiration)", source: "TEST", entries: ["You are proficient with improvised weapons, and your unarmed strike uses a {@dice d4} for damage."], weaponProficiencies: [{improvised: true}], foundryFlags: {faleria: {unarmed: {die: 4}}}},
];
