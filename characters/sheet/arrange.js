import {MAX_COLUMNS, TABS, addCard, addTab, addToTab, cardsOf, changeLook, changeTab, deleteCard, moveTab, phoneOrder, placeCard, placeOnPhone, removeTab, resetTab, sendCard, setColor, setWidth, tabsOf, takeCard} from "../model/layout.js";
import {cardOf, columnWidth, tabsFor} from "./cards.js";
import {colorField, ownGlyph, paint, signField, tabGlyph} from "../looks.js";
import {segments} from "../view.js";
import {goBack, showDetails} from "../details.js";
import {h, icon, iconButton, menuButton, toast} from "../../tools/shared/dom.js";
import {OWN_KINDS} from "./own-cards.js";
import {makeDraggable} from "../drag.js";
import {textField} from "./forms.js";

/**
 * Arranging the sheet: every card of the open tab is a strip with only its name, to drag to another place or onto a tab. A menu does the same.
 * Everything changes the character directly, so undo works as elsewhere. While `session.ui.isArranging`, the sheet shows this in place of its cards.
 */

const isPhone = matchMedia("(max-width: 640px)");
const undoable = (session, text, ...more) => toast(text, ["Undo", () => session.undo()], ...more);

/* ----- A card ----- */

/** Its name, icon and color. */
function showCardForm (session, id) {
	const isThere = () => !id.startsWith("own-") || session.character.cards.some(it => it.id === id);
	const change = (changes, opts) => session.change(it => changeLook(it, id, changes), opts);
	showDetails({
		title: () => isThere() ? cardOf(session, id).name : "",
		subtitle: "How this card looks",
		draw: () => {
			if (!isThere()) return null;
			const {own, sign, color, drawHead, isOwn} = cardOf(session, id);
			return h("div", {class: "fields"},
				!drawHead && [
					textField(session, "card/title", "Name", own, (it, title) => changeLook(it, id, {title: title.trim() ? title : ""}), {placeholder: cardOf({character: {cards: session.character.cards}}, id).name}),
					signField("Icon", sign, to => change({sign: to})),
				],
				colorField("Color", color, to => change({color: to})),
				h("div", {class: "buttons is-wide"},
					!!(own || sign || color) && h("button", {type: "button", class: "button", onclick: () => change({title: "", sign: "", color: ""})}, "Back to the original"),
					isOwn && h("button", {type: "button", class: "button", onclick: () => { goBack(); removeCard(session, id); }}, icon("remove"), "Delete"),
				),
			);
		},
	});
}
function removeCard (session, id) {
	const {name} = cardOf(session, id);
	session.change(it => deleteCard(it, id));
	undoable(session, `The card ${name} was deleted.`);
}
function send (session, card, from, to, open) {
	const {name} = cardOf(session, card);
	session.change(it => sendCard(it, card, from.id, to.id));
	undoable(session, `${name} moved to ${to.label}.`, ["Show", () => open(to)]);
}
/** The tabs that a card can go to. */
const canTake = (tab, card) => !tab.isWhole && !cardsOf(tab).includes(card);

const cardMenu = (session, tab, card, open) => {
	const {columns, top} = tab;
	const order = phoneOrder(tab);
	const list = isPhone.matches ? order : [top, ...columns].find(it => it.includes(card));
	const at = list.indexOf(card);
	const zone = columns.indexOf(list);
	const put = place => session.change(it => placeCard(it, tab.id, card, place));
	const move = to => isPhone.matches ? session.change(it => placeOnPhone(it, tab.id, card, to)) : put({zone: zone < 0 ? "top" : zone, at: to});
	const others = tabsFor(session, {isWithHidden: true}).filter(it => canTake(it, card));
	return [
		at > 0 && ["Up", () => move(at - 1)],
		at < list.length - 1 && ["Down", () => move(at + 2)],
		...!isPhone.matches ? [
			...columns.map((_, i) => i !== zone && [`To column ${i + 1}`, () => put({zone: i})]),
			columns.length < MAX_COLUMNS && (zone < 0 || list.length > 1) && ["To a new column", () => put({zone: "new"})],
			zone >= 0 && ["Over the whole width", () => put({zone: "top"})],
		] : [],
		null,
		!!others.length && ["To another tab", others.map(it => [it.label, () => send(session, card, tab, it, open)])],
		["Take off this tab", () => {
			session.change(it => takeCard(it, tab.id, card));
			undoable(session, `${cardOf(session, card).name} is no longer on ${tab.label}. "Add a card" brings it back.`);
		}],
		!!cardOf(session, card).isOwn && ["Delete", () => removeCard(session, card), {isDanger: true}],
	];
};

/** The places to drop something at: above and below each strip, and what is left of its column. */
function drop (session, tab, card, to, open) {
	const [kind, ...rest] = to.split("/");
	if (kind === "tab") return send(session, card, tab, tabsOf(session.character).find(it => it.id === rest[0]), open);
	const [zone, at] = rest;
	session.change(it => zone === "phone" ? placeOnPhone(it, tab.id, card, Number(at)) : placeCard(it, tab.id, card, {zone: /^\d/.test(zone) ? Number(zone) : zone, at: Number(at)}));
}

function drawStrip (session, tab, card, zone, i, open) {
	const {name, sign, color, isShown} = cardOf(session, card);
	const isGone = isShown && !isShown(session);
	const el = h("div", {class: "strip"},
		h("span", {class: "grip", ariaHidden: "true"}),
		h("button", {"type": "button", "class": "line-main", "title": "Name, icon and color", "data-key": `strip/${card}`, "onclick": () => showCardForm(session, card)},
			ownGlyph(sign), h("span", {class: "line-name"}, name, isGone && h("small", {}, "Shows up once there is something for it"))),
		menuButton(icon("more"), () => cardMenu(session, tab, card, open), {"class": "icon-button", "title": "Move", "ariaLabel": `Move ${name}`, "data-key": `strip/${card}/more`}),
		["is-above", "is-below"].map((half, more) => h("span", {"class": `strip-half ${half}`, "data-drop": `place/${zone}/${i + more}`})),
	);
	return makeDraggable(color ? paint(el, color) : el, {
		getGhost: () => [ownGlyph(sign), name],
		canDrop: to => !to.startsWith("tab/") || canTake(tabsOf(session.character).find(it => it.id === to.slice(4)), card),
		drop: to => drop(session, tab, card, to, open),
	});
}

/* ----- Adding cards ----- */

/** A new card, one that is on another tab, or one that the player made earlier. */
const addCardButton = (session, tab, put, label = "Add a card") => menuButton([icon("add"), label], () => {
	const has = cardsOf(tab);
	const {cards} = session.character;
	const place = card => session.change(it => put(it, card));
	const listOf = ids => [...new Set(ids)].filter(it => !has.includes(it)).map(it => [cardOf(session, it).name, () => place(it)]);
	const usual = TABS.map(it => [it.label, listOf(cardsOf(it))]).filter(([, list]) => list.length);
	const own = listOf(cards.map(it => it.id));
	return [
		...Object.entries(OWN_KINDS).map(([kind, {title}]) => [title, () => {
			let id = null;
			session.change(it => { id = addCard(it, kind); put(it, id); });
			showCardForm(session, id);
		}]),
		null,
		...usual.map(([name, list]) => [`From ${name}`, list]),
		!!own.length && ["Yours", own],
	];
}, {class: "text-button"});

/* ----- The tabs ----- */

function showTabForm (session, id) {
	const find = () => tabsOf(session.character).find(it => it.id === id);
	const change = changes => session.change(it => changeTab(it, id, changes));
	const usual = TABS.find(it => it.id === id);
	showDetails({
		title: () => find()?.label ?? "",
		subtitle: "How this tab looks",
		draw: () => {
			const tab = find();
			return tab && h("div", {class: "fields"},
				textField(session, "tab/label", "Name", tab.label === usual?.label ? "" : tab.label, (it, label) => changeTab(it, id, {label: label.trim() ? label : usual ? "" : "New tab"}), {placeholder: usual?.label ?? "", maxLength: 24}),
				signField("Icon", tab.sign, sign => change({sign: sign || (usual ? "" : "star")}), {none: usual ? "As usual" : "Star"}),
			);
		},
	});
}

function newTab (session, open) {
	let id = null;
	session.change(it => { id = addTab(it, {label: "New tab", sign: "star"}); });
	open({id});
	showTabForm(session, id);
}

/** What can be done with the open tab, and with the whole sheet. */
function drawTools (session, tab, {open, done}) {
	const {character} = session;
	const shown = tabsFor(session);
	const all = tabsFor(session, {isWithHidden: true});
	const at = all.findIndex(it => it.id === tab.id);
	const move = step => session.change(it => moveTab(it, tab.id, all[at + step].id));
	const isLast = !tab.isHidden && shown.length === 1;
	return h("section", {class: "card arrange-tools"},
		h("header", {class: "card-head"},
			h("h2", {}, "Arrange"),
			h("div", {class: "card-actions"},
				menuButton("Back to the original", () => [
					tab.isArranged && !tab.isOwn && [`The cards of ${tab.label}`, () => { session.change(it => resetTab(it, tab.id)); undoable(session, `${tab.label} is as it was.`); }],
					["All tabs, cards and colors", () => { session.change(it => { it.layout = null; }); undoable(session, "Everything is as it was. Your own cards are under \"Add a card\"."); }],
				], {class: "text-button"}),
				h("button", {type: "button", class: "button main", onclick: done}, "Done"),
			),
		),
		h("p", {class: "hint"}, isPhone.matches ? "Hold a card to drag it. Tap it for its name, icon and color. The order here is only for phones." : "Drag cards to where you want them, or onto a tab. Click one for its name, icon and color. Tabs can be dragged too."),
		h("div", {class: "arrange-row"},
			h("strong", {}, tabGlyph(tab), tab.label),
			h("button", {type: "button", class: "button", onclick: () => showTabForm(session, tab.id)}, icon("edit"), "Name and icon"),
			iconButton("back", "Move this tab to the left", () => move(-1), {"disabled": !at, "data-key": "tab/left"}),
			iconButton("open", "Move this tab to the right", () => move(1), {"disabled": at === all.length - 1, "data-key": "tab/right"}),
			tab.isOwn
				? h("button", {type: "button",
					class: "button",
					disabled: isLast,
					onclick: () => {
						open(all[at - 1] ?? all[at + 1]);
						session.change(it => removeTab(it, tab.id));
						undoable(session, `The tab ${tab.label} was deleted. Your own cards on it are under "Add a card".`);
					}}, icon("remove"), "Delete this tab")
				: h("button", {type: "button", class: "button", disabled: isLast, onclick: () => session.change(it => changeTab(it, tab.id, {isHidden: !tab.isHidden}))}, icon(tab.isHidden ? "shown" : "hidden"), tab.isHidden ? "Show this tab" : "Hide this tab"),
			h("button", {type: "button", class: "button", onclick: () => newTab(session, open)}, icon("add"), "New tab"),
		),
		h("div", {class: "arrange-row"}, h("span", {class: "label"}, "Color of the sheet"), colorField(null, character.layout?.color, color => session.change(it => setColor(it, color)))),
	);
}

/** Tabs can be dragged to the place of another one. */
export const dragTab = (session, el, {id, label, sign}) => makeDraggable(el, {
	getGhost: () => [tabGlyph({sign}), label],
	canDrop: to => to.startsWith("tab/") && to !== `tab/${id}`,
	drop: to => session.change(it => moveTab(it, id, to.slice(4))),
});

/* ----- The open tab ----- */

const WIDTHS = [["narrow", "Narrow"], ["", "Normal"], ["wide", "Wide"]];

/** `open(tab)` shows another tab, and `done()` ends arranging. */
export function drawArrange (session, tab, how) {
	const {open} = how;
	const tools = drawTools(session, tab, how);
	if (tab.isWhole) return [tools, h("p", {class: "note"}, "This tab has a card for each creature that is with you, so there is nothing to arrange on it.")];
	const strips = (ids, zone) => ids.map((it, i) => drawStrip(session, tab, it, zone, i, open));
	if (isPhone.matches) {
		const order = phoneOrder(tab);
		return [tools, h("div", {"class": "strips", "data-drop": `place/phone/${order.length}`}, strips(order, "phone"), addCardButton(session, tab, (it, card) => { addToTab(it, tab.id, card); placeOnPhone(it, tab.id, card, Infinity); }))];
	}
	const {top, columns, widths} = tab;
	const isFull = columns.length >= MAX_COLUMNS;
	const grid = h("div", {class: "arrange-columns"},
		columns.map((ids, i) => h("div", {"class": "strips", "data-drop": `place/${i}/${ids.length}`},
			h("div", {class: "strips-head"}, h("span", {class: "label"}, `Column ${i + 1}`), columns.length > 1 && segments(WIDTHS, widths[i] ?? "", to => session.change(it => setWidth(it, tab.id, i, to)), {key: `width/${i}`})),
			strips(ids, i),
			addCardButton(session, tab, (it, card) => placeCard(it, tab.id, card, {zone: i})),
		)),
		!isFull && h("div", {"class": "strips is-new", "data-drop": "place/new/0"}, h("span", {class: "label"}, "Drag a card here for a new column")),
	);
	grid.style.setProperty("--columns", [...columns.map((_, i) => columnWidth(widths[i])), ...isFull ? [] : ["minmax(0, 0.5fr)"]].join(" "));
	return [
		tools,
		h("div", {"class": "strips is-top", "data-drop": `place/top/${top.length}`}, h("span", {class: "label"}, "Over the whole width"), strips(top, "top")),
		grid,
	];
}
