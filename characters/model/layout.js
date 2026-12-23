/**
 * Where the cards of the sheet are: the tabs, and the cards that each shows, in columns. The player can arrange them, which is stored in `character.layout`
 * as what differs from TABS, so that what the app gets later still shows up:
 *
 *   order   the tabs by their id, once the player moved one
 *   tabs    by id: {label, sign, isHidden}, and once its cards were moved {top, columns, widths, without}, with the usual cards that were taken away in
 *           `without`. `phone` is the order on a phone, where all cards are below each other. A tab that the player made has `isOwn`
 *   looks   by the id of a card: {title, sign, color}
 *   color   of the whole sheet
 *
 * The player's own cards are in `character.cards`, wherever they are shown: {id, kind: "text" | "counters" | "pins", text, counters, pins} (see sheet/own-cards.js).
 */

/**
 * `top` goes across all columns, and `phone` is what comes first there. The cards themselves are in sheet/cards.js.
 * As long as nothing was moved, the columns are as wide as style.css says; `widths` are close to that, for when something was.
 */
export const TABS = [
	{id: "main", label: "Main", sign: "address-card", columns: [["abilities", "items", "passives", "proficiencies"], ["attacks", "actives", "spells", "defenses"], ["skills"]], phone: ["abilities", "attacks", "skills", "actives", "spells", "defenses", "items", "passives", "proficiencies"]},
	{id: "round", label: "Round", sign: "hourglass-half", top: ["roundBar"], columns: [["turnAction"], ["turnBonus"], ["turnReaction", "turnFree"], ["turnLog"]], widths: ["", "", "", "narrow"]},
	{id: "actions", label: "Actions", sign: "swords", columns: [["action"], ["bonusAction"], ["reaction", "others"]]},
	{id: "spells", label: "Spells", sign: "wand-sparkles", columns: [["spellList"], ["casting"]], widths: ["wide", "narrow"], phone: ["casting", "spellList"]},
	{id: "summons", label: "Summons", sign: "paw", isWhole: true}, // has as many cards as there are creatures
	{id: "items", label: "Items", sign: "backpack", columns: [["equipment", "companions"], ["infusions", "purse", "inventory"]], widths: ["narrow", ""]},
	{id: "features", label: "Features", sign: "star", columns: [["featureList"], ["defenses", "proficiencies"]], widths: ["wide", "narrow"]},
	{id: "notes", label: "Notes", sign: "feather", top: ["notes"], columns: [["looks"], ["personality"], ["story"]]},
];
export const MAX_COLUMNS = 4;

export const cardsOf = ({top = [], columns = []}) => [...top, ...columns.flat()];
const USUAL_CARDS = new Set(TABS.flatMap(cardsOf));

/** An order with everything there is: what it doesn't have yet goes behind what it usually follows. */
function complete (order, usual) {
	const out = order.filter(it => usual.includes(it));
	for (const [i, it] of usual.entries()) if (!out.includes(it)) out.splice(i ? out.indexOf(usual[i - 1]) + 1 : 0, 0, it);
	return out;
}

function readTab (tab, {without = [], ...changes} = {}, isThere = () => true) {
	const out = {top: [], columns: [], widths: [], ...tab, ...changes};
	out.isArranged = !!changes.columns;
	if (!out.isArranged) return out;
	out.top = out.top.filter(isThere);
	out.columns = out.columns.map(ids => ids.filter(isThere));
	const placed = cardsOf(out);
	const isNew = it => !placed.includes(it) && !without.includes(it);
	out.top.push(...(tab.top ?? []).filter(isNew));
	for (const [i, ids] of (tab.columns ?? []).entries()) out.columns[Math.min(i, out.columns.length - 1)].push(...ids.filter(isNew));
	return out;
}

/** The tabs in their order, each with its cards: {id, label, sign, isHidden, isOwn, isWhole, isArranged, top, columns, widths, phone}. */
export function tabsOf ({layout, cards}) {
	const changes = layout?.tabs ?? {};
	const isThere = id => USUAL_CARDS.has(id) || cards.some(it => it.id === id);
	const all = [...TABS, ...Object.keys(changes).filter(id => changes[id].isOwn).map(id => ({id}))].map(it => readTab(it, changes[it.id], isThere));
	return complete(layout?.order ?? [], all.map(it => it.id)).map(id => all.find(it => it.id === id));
}
const findTab = (character, id) => tabsOf(character).find(it => it.id === id);

/** The cards of a tab in the order of a phone. */
export const phoneOrder = tab => complete(tab.phone ?? [], cardsOf(tab));

/* ----- Tabs ----- */

const changesOf = (character, id) => {
	character.layout ??= {};
	character.layout.tabs ??= {};
	return character.layout.tabs[id] ??= {};
};

/** Change its {label, sign, isHidden}. What is empty is as usual again. */
export function changeTab (character, id, changes) {
	const own = changesOf(character, id);
	for (const [key, val] of Object.entries(changes)) {
		if (val) own[key] = val;
		else delete own[key];
	}
}

/** Put a tab in the place of another one. */
export function moveTab (character, id, to) {
	const order = tabsOf(character).map(it => it.id);
	const at = order.indexOf(to);
	order.splice(order.indexOf(id), 1);
	order.splice(at, 0, id);
	character.layout = {...character.layout, order};
}

export function addTab (character, {label, sign}) {
	const id = `tab-${crypto.randomUUID()}`;
	Object.assign(changesOf(character, id), {isOwn: true, label, sign, top: [], columns: [[], []], widths: []});
	character.layout.order?.push(id);
	return id;
}
/** Remove a tab that the player made. Its cards stay, to show elsewhere. */
export function removeTab ({layout}, id) { delete layout.tabs[id]; }

/** The usual cards again. What the tab is called stays. */
export function resetTab ({layout}, id) { for (const key of ["top", "columns", "widths", "without", "phone"]) delete layout.tabs[id]?.[key]; }

/* ----- Cards ----- */

function arrange (character, id, fn) {
	const {top, columns, widths} = findTab(character, id);
	const tab = {top: [...top], columns: columns.map(it => [...it]), widths: columns.map((_, i) => widths[i] ?? "")};
	fn(tab);
	const placed = cardsOf(tab);
	Object.assign(changesOf(character, id), tab, {without: cardsOf(TABS.find(it => it.id === id) ?? {}).filter(it => !placed.includes(it))});
}

/** Take a card out of its list. A column that has nothing left goes. */
function takeOut (tab, card) {
	const list = [tab.top, ...tab.columns].find(it => it.includes(card));
	if (!list) return;
	list.splice(list.indexOf(card), 1);
	const column = tab.columns.indexOf(list);
	if (column < 0 || list.length || tab.columns.length === 1) return;
	tab.columns.splice(column, 1);
	tab.widths.splice(column, 1);
}

/** Put a card in a tab, before the one that is at that place now. `zone` is "top", the number of a column, or "new" for another column. */
export function placeCard (character, id, card, {zone, at = Infinity}) {
	arrange(character, id, tab => {
		if (zone === "new") tab.columns.push([]);
		const list = zone === "top" ? tab.top : zone === "new" ? tab.columns.at(-1) : tab.columns[zone];
		const next = list.slice(at).find(it => it !== card);
		if (list.includes(card)) list.splice(list.indexOf(card), 1);
		else takeOut(tab, card);
		list.splice(next ? list.indexOf(next) : list.length, 0, card);
	});
}

/** The same for a phone: before the one that is at that place in its order. */
export function placeOnPhone (character, id, card, at) {
	const order = phoneOrder(findTab(character, id));
	const next = order.slice(at).find(it => it !== card);
	const phone = order.filter(it => it !== card);
	phone.splice(next ? phone.indexOf(next) : phone.length, 0, card);
	changesOf(character, id).phone = phone;
}

/** Put a card at the end of the shortest column. */
export function addToTab (character, id, card) {
	const {columns} = findTab(character, id);
	const lengths = columns.map(it => it.length);
	placeCard(character, id, card, {zone: lengths.indexOf(Math.min(...lengths))});
}

export const takeCard = (character, id, card) => arrange(character, id, tab => takeOut(tab, card));

/** Move a card to another tab, unless that has it already. */
export function sendCard (character, card, from, to) {
	if (!cardsOf(findTab(character, to)).includes(card)) addToTab(character, to, card);
	takeCard(character, from, card);
}

/** How wide a column is: "narrow", "wide", or "" for usual. */
export const setWidth = (character, id, column, width) => arrange(character, id, tab => { tab.widths[column] = width; });

/* ----- How they look ----- */

export const lookOf = ({layout}, card) => layout?.looks?.[card] ?? {};
/** Change its {title, sign, color}. What is empty is as usual again. */
export function changeLook (character, card, changes) {
	character.layout ??= {};
	const looks = character.layout.looks ??= {};
	const look = Object.fromEntries(Object.entries({...looks[card], ...changes}).filter(([, val]) => val));
	if (Object.keys(look).length) looks[card] = look;
	else delete looks[card];
}
export function setColor (character, color) {
	character.layout = {...character.layout, color};
	if (!color) delete character.layout.color;
}

/* ----- The player's own cards ----- */

export function addCard (character, kind) {
	const id = `own-${crypto.randomUUID()}`;
	character.cards.push({id, kind, ...kind === "text" ? {text: ""} : {[kind]: []}});
	return id;
}
export function deleteCard (character, id) {
	character.cards = character.cards.filter(it => it.id !== id);
	if (character.layout?.looks) delete character.layout.looks[id];
}
export const changeCard = ({cards}, id, fn) => fn(cards.find(it => it.id === id));
