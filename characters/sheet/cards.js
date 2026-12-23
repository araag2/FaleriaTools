import {abilities, defenses, proficiencies, skills} from "./stats.js";
import {action, actives, attacks, bonusAction, others, reaction} from "./actions.js";
import {casting, spellList, spells} from "./spells.js";
import {featureList, passives} from "./features.js";
import {inventory, items, purse} from "./items.js";
import {looks, notes, personality, story} from "./notes.js";
import {roundBar, turnAction, turnBonus, turnFree, turnLog, turnReaction} from "./round.js";
import {equipment} from "./equipment.js";
import {h} from "../../tools/shared/dom.js";

/**
 * The cards of the sheet, and the tabs with the cards they show, in columns. On a phone, the columns come below each other.
 * A card: {title, draw(session), isShown(session), drawActions(session)}, with the last for buttons next to the title.
 * The title can be a function, and `drawHead(session)` replaces the whole heading. The cards in `top` go across all columns.
 */
const CARDS = {abilities, skills, attacks, actives, spells, items, passives, defenses, proficiencies, action, bonusAction, reaction, others, casting, spellList, equipment, purse, inventory, featureList, notes, looks, personality, story, roundBar, turnAction, turnBonus, turnReaction, turnFree, turnLog};

export const TABS = [
	{id: "main", label: "Main", sign: "address-card", columns: [["abilities", "skills"], ["attacks", "actives", "spells"], ["defenses", "items", "passives", "proficiencies"]]},
	{id: "round", label: "Round", sign: "hourglass-half", top: ["roundBar"], columns: [["turnAction"], ["turnBonus"], ["turnReaction", "turnFree"], ["turnLog"]]},
	{id: "actions", label: "Actions", sign: "swords", columns: [["action"], ["bonusAction"], ["reaction", "others"]]},
	{id: "spells", label: "Spells", sign: "wand-sparkles", columns: [["spellList"], ["casting"]], isShown: ({sheet}) => !!sheet.spellcasting.sources.length},
	{id: "items", label: "Items", sign: "backpack", columns: [["equipment"], ["purse", "inventory"]]},
	{id: "features", label: "Features", sign: "star", columns: [["featureList"], ["defenses", "proficiencies"]]},
	{id: "notes", label: "Notes", sign: "feather", top: ["notes"], columns: [["looks"], ["personality"], ["story"]]},
];

function drawCard (id, session) {
	const {title, drawHead, drawActions, draw} = CARDS[id];
	return h("section", {class: `card card-${id}`},
		h("header", {class: "card-head"}, drawHead ? drawHead(session) : [h("h2", {}, typeof title === "function" ? title() : title), drawActions && h("div", {class: "card-actions"}, drawActions(session))]),
		draw(session),
	);
}

export function drawCards (session, {top = [], columns}) {
	const draw = ids => ids.filter(it => CARDS[it].isShown?.(session) ?? true).map(it => drawCard(it, session));
	return [
		...draw(top),
		...columns.map(draw).filter(it => it.length).map(it => h("div", {class: "column"}, it)),
	];
}
