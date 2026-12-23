import {abilities, defenses, proficiencies, skills} from "./stats.js";
import {about, notes} from "./notes.js";
import {action, actives, attacks, bonusAction, others, reaction} from "./actions.js";
import {casting, spellList, spells} from "./spells.js";
import {coins, inventory, items, load} from "./items.js";
import {featureList, passives} from "./features.js";
import {h} from "../../tools/shared/dom.js";

/**
 * The cards of the sheet, and the tabs with the cards they show, in columns. On a phone, the columns come below each other.
 * A card: {title, draw(session), isShown(session), drawActions(session)}, with the last for buttons next to the title.
 */
const CARDS = {abilities, skills, attacks, actives, spells, items, passives, defenses, proficiencies, action, bonusAction, reaction, others, casting, spellList, inventory, coins, load, featureList, notes, about};

export const TABS = [
	{id: "main", label: "Main", sign: "address-card", columns: [["abilities", "skills"], ["attacks", "actives", "spells"], ["defenses", "items", "passives", "proficiencies"]]},
	{id: "actions", label: "Actions", sign: "swords", columns: [["action"], ["bonusAction", "reaction"], ["others"]]},
	{id: "spells", label: "Spells", sign: "wand-sparkles", columns: [["spellList"], ["casting"]], isShown: ({sheet}) => !!sheet.spellcasting.sources.length},
	{id: "items", label: "Items", sign: "backpack", columns: [["inventory"], ["coins", "load"]]},
	{id: "features", label: "Features", sign: "star", columns: [["featureList"], ["defenses", "proficiencies"]]},
	{id: "notes", label: "Notes", sign: "feather", columns: [["notes"], ["about"]]},
];

function drawCard (id, session) {
	const {title, drawActions, draw} = CARDS[id];
	return h("section", {class: `card card-${id}`}, h("header", {class: "card-head"}, h("h2", {}, title), drawActions && h("div", {class: "card-actions"}, drawActions(session))), draw(session));
}

export const drawCards = (session, {columns}) => columns
	.map(column => column.filter(it => CARDS[it].isShown?.(session) ?? true))
	.filter(column => column.length)
	.map(column => h("div", {class: "column"}, column.map(it => drawCard(it, session))));
