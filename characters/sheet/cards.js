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
import {cardsOf, lookOf, phoneOrder, tabsOf} from "../model/layout.js";
import {ownCard} from "./own-cards.js";
import {ownGlyph, paint} from "../looks.js";
import {redraw} from "../view.js";
import {h, icon} from "../../tools/shared/dom.js";

/**
 * The cards of the sheet. Which tab shows them, and where, is in model/layout.js. On a phone, all cards of a tab come below each other.
 * A card: {title, draw(session), isShown(session), drawActions(session)}, with the last for buttons next to the title.
 * The title can be a function, and `drawHead(session)` replaces the whole heading: those have their name in NAMES.
 * A card with a title folds to only that; a column where everything is folded makes room for the others.
 */
const CARDS = {abilities, skills, attacks, actives, spells, items, passives, defenses, proficiencies, action, bonusAction, reaction, others, casting, spellList, equipment, companions, infusions, purse, inventory, featureList, notes, looks, personality, story, roundBar, turnAction, turnBonus, turnReaction, turnFree, turnLog};
const NAMES = {roundBar: "The round", turnAction: "Action", turnBonus: "Bonus action", turnReaction: "Reaction", turnFree: "Free and other", action: "Action", bonusAction: "Bonus action", reaction: "Reaction", others: "Free and other"};

/** A card with how the player wants it to look: `own` is the name they gave it, and `name` what it is called in any case. */
export function cardOf ({character}, id) {
	const its = character.cards.find(it => it.id === id);
	const card = its ? ownCard(its) : CARDS[id];
	const {title: own, sign, color} = lookOf(character, id);
	return {...card, own, sign, color, name: own || NAMES[id] || card.title};
}

/** Some tabs are only there when there is something for them. */
const TABS_SHOWN = {spells: ({sheet}) => !!sheet.spellcasting.sources.length, summons: ({character}) => !!character.state.summons.length};
/** The tabs in their order, with those that the player hid only if asked. */
export const tabsFor = (session, {isWithHidden = false} = {}) => tabsOf(session.character).filter(it => (isWithHidden || !it.isHidden) && (TABS_SHOWN[it.id]?.(session) ?? true));

const isFolded = ({drawHead}, id, {character: {view}}) => !drawHead && !!view.folded?.[`card/${id}`];

/** The name of a card, which folds it. */
function drawTitle ({own, sign, title}, id, session, isNow) {
	return h("h2", {}, h("button", {
		"type": "button",
		"class": "card-title",
		"ariaExpanded": `${!isNow}`,
		"title": isNow ? "Show" : "Fold away",
		"data-key": `card/${id}`,
		"onclick": () => session.look(view => { (view.folded ??= {})[`card/${id}`] = !isNow; }),
	}, ownGlyph(sign), own || (typeof title === "function" ? title() : title), icon("down")));
}

function drawCard (id, session, order) {
	const card = cardOf(session, id);
	const {drawHead, drawActions, draw, color} = card;
	const isNow = isFolded(card, id, session);
	const el = h("section", {class: `card card-${id} ${isNow ? "is-folded" : ""}`},
		h("header", {class: "card-head"}, drawHead ? drawHead(session) : [drawTitle(card, id, session, isNow), !isNow && drawActions && h("div", {class: "card-actions"}, drawActions(session))]),
		!isNow && draw(session),
	);
	el.style.setProperty("--order", order.indexOf(id));
	return color ? paint(el, color) : el;
}

const WIDTHS = {narrow: "minmax(0, 0.65fr)", wide: "minmax(0, 1.6fr)"};
/** How wide the player made a column, for the styles. */
export const columnWidth = width => WIDTHS[width] ?? "minmax(0, 1fr)";

/** Fill `el` with the cards of a tab. */
export function drawCards (el, session, tab) {
	if (tab.isWhole) return redraw(el, drawSummons(session));
	const {top, columns, widths, isArranged} = tab;
	const order = phoneOrder(tab);
	const shown = ids => ids.filter(it => cardOf(session, it).isShown?.(session) ?? true);
	const draw = ids => ids.map(it => drawCard(it, session, order));
	const filled = columns.map((ids, i) => ({ids: shown(ids), width: widths[i]})).filter(it => it.ids.length);
	const isNarrow = ids => ids.every(it => isFolded(cardOf(session, it), it, session));
	// The styles say how wide the usual columns of a tab are, and the player once it is arranged. One that is folded is as wide as its names
	el.style.setProperty("--columns", filled.map(({ids, width}, i) => isNarrow(ids) ? "max-content" : isArranged ? columnWidth(width) : `var(--column-${i + 1}, minmax(0, 1fr))`).join(" "));
	el.classList.toggle("is-arranged", isArranged);
	redraw(el,
		draw(shown(top)),
		filled.map(({ids}) => h("div", {class: `column ${isNarrow(ids) ? "is-folded" : ""}`}, draw(ids))),
		!cardsOf(tab).length && h("p", {class: "note"}, "This tab is empty. Add cards to it with \"Arrange cards and tabs\", in the menu at the top."),
	);
}
