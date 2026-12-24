import {foldable} from "./view.js";
import {h} from "../tools/shared/dom.js";
import {showDetails} from "./details.js";

/** A short guide for players, inside the app so that it is there without internet too. */

const PARTS = [
	["Make a character", [
		"Tap \"New character\" and fill in the steps in any order. A mark shows what is left to choose, and you can change everything later with \"Edit choices\" in the ···\u00a0menu.",
		"Start at level 0 with an Aspiration, or at any level. If something doesn't follow the rules you get a warning, but nothing is blocked: your table decides.",
	]],
	["Play", [
		"Tap a number to roll it, and a name to read about it. To use your own dice, turn rolling off in the ···\u00a0menu.",
		"Use − and + next to your hit points for damage and healing. The rests give back everything that they should.",
		"The arrow at the top takes back your last change, as often as you like.",
	]],
	["Combat", [
		"The Round tab shows what you can do with your action, bonus action and reaction, and marks what you used. \"Next round\" makes everything ready again and counts down your buffs.",
		"Buffs, conditions and creatures that you summon are added below your hit points.",
	]],
	["Items", [
		"\"Add items\" finds every item of the books, and lets you make your own. Drag an item onto a place to wear it. On a phone, hold it for a moment first.",
		"Only what you wear counts for your numbers. If it needs attunement, attune to it as well.",
	]],
	["Level up", [
		"\"Level up\" below your name shows only what is new. If it was a mistake, take the level back in the ···\u00a0menu. What you chose comes back when you level up again.",
	]],
	["Make it yours", [
		"\"Arrange cards and tabs\" in the ···\u00a0menu lets you move, hide, rename and color cards, make new tabs, and add cards of your own: a text, counters, or your favorite attacks, features, spells and items.",
		"The ··· of a feature or item changes its name, text, uses, icon and color, or makes a copy of it.",
		"Is a number not what it should be? Tap its name to see where it comes from, and set it by hand.",
	]],
	["Keep it safe", [
		"Characters are saved in this browser, on this device only. If you clear the data of the browser, they are gone.",
		"\"Export as a file\" makes a copy. With \"Import\", you open it on another device. Do it now and then, for example after a session.",
	]],
	["Install it, and use it without internet", [
		"On a computer or an Android phone, tap \"Install as an app\" below your characters. On an iPhone or iPad, open it in Safari, tap Share, then \"Add to Home Screen\".",
		"Once \"Also works without internet\" shows up below your characters, you no longer need a connection to play. New versions of the books come by themselves the next time you are online.",
	]],
];

/** [title, texts]: instead of a text, it can be a function that draws something. */
export const showParts = parts => showDetails({
	title: "How it works",
	content: h("div", {class: "guide"}, parts.map(([title, texts], i) => foldable(title, {class: "foldable group", isOpen: !i, draw: () => texts.map(it => typeof it === "function" ? it() : h("p", {}, it))}))),
});
export const showGuide = () => showParts(PARTS);
