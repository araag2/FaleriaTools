import {abilities, defenses, proficiencies, skills} from "./stats.js";
import {action, actives, attacks, bonusAction, others, reaction} from "./actions.js";
import {casting, spellList, spells} from "./spells.js";
import {featureList, passives} from "./features.js";
import {infusions} from "./infusions.js";
import {inventory, items, purse} from "./items.js";
import {looks, notes, personality, story} from "./notes.js";
import {roundBar, turnAction, turnBonus, turnFree, turnLog, turnReaction} from "./round.js";
import {companions, equipment} from "./equipment.js";
import {drawSummons} from "./summons.js";
import {redraw} from "../view.js";
import {h, icon} from "../../tools/shared/dom.js";

/**
 * The cards of the sheet, and the tabs with the cards they show, in columns. On a phone, the columns come below each other.
 * A card: {title, draw(session), isShown(session), drawActions(session)}, with the last for buttons next to the title.
 * The title can be a function, and `drawHead(session)` replaces the whole heading. The cards in `top` go across all columns.
 * A card with a title folds to only that; a column where everything is folded makes room for the others.
 */
const CARDS = {abilities, skills, attacks, actives, spells, items, passives, defenses, proficiencies, action, bonusAction, reaction, others, casting, spellList, equipment, companions, infusions, purse, inventory, featureList, notes, looks, personality, story, roundBar, turnAction, turnBonus, turnReaction, turnFree, turnLog};

export const TABS = [
	{id: "main", label: "Main", sign: "address-card", columns: [["abilities", "items", "passives", "proficiencies"], ["attacks", "actives", "spells", "defenses"], ["skills"]]},
	{id: "round", label: "Round", sign: "hourglass-half", top: ["roundBar"], columns: [["turnAction"], ["turnBonus"], ["turnReaction", "turnFree"], ["turnLog"]]},
	{id: "actions", label: "Actions", sign: "swords", columns: [["action"], ["bonusAction"], ["reaction", "others"]]},
	{id: "spells", label: "Spells", sign: "wand-sparkles", columns: [["spellList"], ["casting"]], isShown: ({sheet}) => !!sheet.spellcasting.sources.length},
	{id: "summons", label: "Summons", sign: "paw", draw: drawSummons, isShown: ({character}) => !!character.state.summons.length},
	{id: "items", label: "Items", sign: "backpack", columns: [["equipment", "companions"], ["infusions", "purse", "inventory"]]},
	{id: "features", label: "Features", sign: "star", columns: [["featureList"], ["defenses", "proficiencies"]]},
	{id: "notes", label: "Notes", sign: "feather", top: ["notes"], columns: [["looks"], ["personality"], ["story"]]},
];

const isFolded = (id, {character: {view}}) => !CARDS[id].drawHead && !!view.folded?.[`card/${id}`];

/** The name of a card, which folds it. */
function drawTitle (id, session) {
	const {title} = CARDS[id];
	const isNow = isFolded(id, session);
	return h("h2", {}, h("button", {
		"type": "button",
		"class": "card-title",
		"ariaExpanded": `${!isNow}`,
		"title": isNow ? "Show" : "Fold away",
		"data-key": `card/${id}`,
		"onclick": () => session.look(view => { (view.folded ??= {})[`card/${id}`] = !isNow; }),
	}, typeof title === "function" ? title() : title, icon("down")));
}

function drawCard (id, session) {
	const {drawHead, drawActions, draw} = CARDS[id];
	const isOpen = !isFolded(id, session);
	return h("section", {class: `card card-${id} ${isOpen ? "" : "is-folded"}`},
		h("header", {class: "card-head"}, drawHead ? drawHead(session) : [drawTitle(id, session), isOpen && drawActions && h("div", {class: "card-actions"}, drawActions(session))]),
		isOpen && draw(session),
	);
}

/** Fill `el` with the cards of a tab. One that has as many cards as there are creatures and the like draws them itself. */
export function drawCards (el, session, {top = [], columns, draw: drawAll}) {
	if (drawAll) return redraw(el, drawAll(session));
	const shown = ids => ids.filter(it => CARDS[it].isShown?.(session) ?? true);
	const draw = ids => ids.map(it => drawCard(it, session));
	const filled = columns.map(shown).filter(it => it.length);
	const isNarrow = ids => ids.every(it => isFolded(it, session));
	// The styles say how wide the columns of a tab are; one that is folded is as wide as its names
	el.style.setProperty("--columns", filled.map((ids, i) => isNarrow(ids) ? "max-content" : `var(--column-${i + 1}, minmax(0, 1fr))`).join(" "));
	redraw(el, draw(shown(top)), filled.map(ids => h("div", {class: `column ${isNarrow(ids) ? "is-folded" : ""}`}, draw(ids))));
}
