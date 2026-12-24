/**
 * What the tours say. Each step points at an element of the page with `data-tour="<at>"`, the first one that is visible.
 * A step without one is left out: the player can move and hide cards, and a phone shows less at a time.
 */
export const TOURS = {
	creator: [
		{at: "steps", title: "One step at a time", text: "These are the steps. Do them in any order: each one shows what is left to choose, or a check mark once it is done."},
		{at: "step", title: "Choose, and read about it", text: "Tap something to pick it and see what it does. Nothing is final: pick something else whenever you like, also after you started to play."},
		{at: "name", title: "A name", text: "Give your character a name now or later. Everything is saved by itself."},
		{at: "left", title: "What is left", text: "This tells you what you still have to choose. Tap it to go there. It is fine to play before everything is chosen."},
		{at: "go-on", title: "On to the next step", text: "This button goes on. After the last step, it opens your character sheet."},
	],
	sheet: [
		{at: "ability", title: "Tap a number to roll it", text: "That rolls a d20 and adds the number. Tap the name to see where the number comes from. If you roll real dice, turn this off in the ··· menu."},
		{at: "hp", title: "Hit points", text: "− and + take or give back 1. Tap the number between them for more damage or healing, and for temporary hit points."},
		{at: "rests", title: "Rests", text: "A rest gives back what it should: hit points, spell slots, and the uses of your features."},
		{at: "state", title: "What you are under", text: "Add conditions, buffs and creatures that you summon. Your numbers and rolls follow them."},
		{at: "tabs", title: "The rest of your sheet", text: "Combat is for your turn in a fight. The others have your spells, items, features and notes."},
		{at: "more", title: "Everything else", text: "Change your choices, arrange the sheet your way, or export a copy to keep it safe. The arrow next to it takes back your last change."},
	],
	combat: [
		{at: "turn", title: "What a turn is made of", text: "On your turn you can move, take one action, and take one bonus action if something gives you one. A reaction is for the turns of others. Each has its own list of what you can do."},
		{at: "attack", title: "Do something", text: "This button does it: it rolls the dice, and marks your action as used. Tap the name next to it to read about it first."},
		{at: "acts", title: "What everyone can do", text: "Dash, Dodge, Help and the like. Tap one to see what it does before you use it."},
		{at: "saves", title: "When the DM asks for a save", text: "These are your saving throws. Tap a number to roll it. Those in color are the ones you are good at."},
		{at: "start", title: "When a fight starts", text: "Roll initiative here. From then on, you also see how far you can still move, and a button for the next round."},
		{at: "next", title: "When your next turn begins", text: "This makes everything ready again, and counts down your buffs. What you did before stays in the log."},
		{at: "tab-actions", title: "Combat or Actions?", text: "Combat keeps track of your turn. Actions is a plain list of the same things, to look something up."},
	],
};
