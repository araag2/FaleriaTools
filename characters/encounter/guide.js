import {h} from "../../tools/shared/dom.js";
import {showParts} from "../guide.js";

/** How the tracker works, for the DM. */

const KEYS = [["N", "Next turn"], ["P", "Previous turn"], ["S", "Show whose turn it is"], ["T", "Choose who the last roll is for"], ["R", "Reaction used, or not"], ["E", "Add a condition, spell or tag"], ["L", "Open or close the log"], ["D", "Type dice"], ["Ctrl Z", "Undo"], ["Esc", "Done choosing, or close"]];
const drawKeys = () => h("dl", {class: "guide-keys"}, KEYS.map(([key, txt]) => h("div", {}, h("dt", {}, h("kbd", {}, key)), h("dd", {}, txt))));

const PARTS = [
	["Prepare a fight", [
		"\"Party\" adds your players' characters. Type in their numbers once, or take them from their character sheets: players export those as a file.",
		"\"Monsters\" finds every creature of the books, or lets you make your own. Those in reserve wait below the list until you bring them in.",
		"The word below the list says how hard the fight is for your party. Click it to see why.",
		"The pencil of a stat block changes a monster: its numbers, attacks and texts, for one or for all of its kind.",
	]],
	["Run it", [
		"\"Start\" rolls for the monsters, and you type what the players rolled. Then \"Next turn\" goes on. The stat block that you read stays open.",
		"Click an attack or ability to roll it, with its damage. If you want the app to apply it, click \"Choose target\" and then who it is for. In the bar at the bottom, you can still change it to half, double or none.",
		"Click the hit points of anyone to type damage or healing, such as 14, 3d6 or 14 fire. \"Select several\" in the ··· menu is for changing many at once. With a mouse, you can also hold Ctrl and click them.",
		"The arrow at the top takes back your last change, as often as you like.",
	]],
	["Conditions, spells and tags", [
		"\"Effect\" puts something on a creature: a condition, a spell, or a tag with your own word and color. Click it to say how long it lasts, who concentrates on it, or which save ends it.",
		"The app counts the rounds, and asks for the saves when they are due: at the end of a turn, or after damage to someone who concentrates.",
	]],
	["Bosses and minions", [
		"In the ··· menu, \"Add a boss phase\" sets what happens at a number of hit points. The app tells you once it begins. Mythic creatures have theirs already.",
		"\"Make it a minion\" is for those that drop with any damage.",
		"\"In its lair\" gives a creature its lair actions, with a turn on initiative 20.",
	]],
	["Share with players", [
		"The button with the antenna gives you a link. Players who open it see the order of turns on their own phones. It also works on a second screen, and stays the same for all your fights.",
		"You choose what they see of monsters. In the ··· menu of a monster, you can hide it or give it another name for them.",
	]],
	["After the fight", [
		"\"End the fight\" keeps the hit points of your party for the next one, until you click \"Long rest\". \"Reset the fight\" brings everyone back to how they were before it.",
		"Encounters are saved in this browser, on this device only. \"Export as a file\" makes a copy that you can open elsewhere.",
	]],
	["Keys", [drawKeys]],
];

/** Phones and tablets have no keys. */
export const showEncounterGuide = () => showParts(PARTS.filter(([title]) => title !== "Keys" || matchMedia("(hover: hover)").matches));
