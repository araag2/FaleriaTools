import {RESTS} from "../model/bonuses.js";
import {areaOf, selectField, textField} from "./forms.js";
import {drawAttack} from "./actions.js";
import {changeCard} from "../model/layout.js";
import {describeUses, drawStepper, drawUses, pAskLeft} from "../uses.js";
import {drawFeature, shownFeatures} from "./features.js";
import {drawItem} from "./items.js";
import {allSpells, drawSpellRow} from "./spells.js";
import {goBack, showDetails} from "../details.js";
import {h, icon, iconButton, toast} from "../../tools/shared/dom.js";
import {refOf} from "../model/character.js";
import {searchInput} from "../view.js";

/** The cards that a player makes: a text, counters, or favorites, which are things from elsewhere on the sheet. What is on them is in `character.cards`. */

/* ----- Counters ----- */

const setCounter = (session, card, id, fn, opts) => session.change(it => changeCard(it, card.id, ({counters}) => fn(counters.find(own => own.id === id), counters)), opts);

function showCounter (session, card, id) {
	const get = () => session.character.cards.find(it => it.id === card.id)?.counters.find(it => it.id === id);
	const put = key => (character, val) => changeCard(character, card.id, ({counters}) => { counters.find(it => it.id === id)[key] = val; });
	showDetails({
		title: () => get()?.name || "Counter",
		draw: () => {
			const now = get();
			return now && h("div", {class: "fields"},
				textField(session, "counter/name", "Name", now.name, put("name")),
				textField(session, "counter/max", "At most", now.max, put("max"), {placeholder: "No limit", title: "A number, or a formula with level, prof and str, dex, con, int, wis or cha"}),
				!!now.max && selectField(session, "counter/per", "Comes back after", RESTS, now.per, put("per")),
				h("p", {class: "hint field is-wide"}, now.max ? "Tap its points to use them. They come back with the rest you set." : "Without a limit, it only counts. With one, it has points that come back with a rest."),
				h("div", {class: "buttons is-wide"}, h("button", {type: "button", class: "button", onclick: () => { goBack(); removeCounter(session, card, now); }}, icon("remove"), "Delete")),
			);
		},
	});
}
function removeCounter (session, card, {id, name}) {
	setCounter(session, card, id, (it, all) => { all.splice(all.indexOf(it), 1); });
	toast(`${name || "The counter"} was deleted.`, ["Undo", () => session.undo()]);
}
function addCounter (session, card) {
	const id = crypto.randomUUID();
	session.change(it => changeCard(it, card.id, ({counters}) => counters.push({id, name: "", max: "", per: "long", value: 0})));
	showCounter(session, card, id);
}

function drawCounter (session, card, it) {
	const {id, name, max, value = 0} = it;
	const uses = max ? session.sheet.resources.find(own => own.id === id) : null;
	const set = to => setCounter(session, card, id, own => { own.value = to; });
	return h("div", {class: "line"},
		h("button", {type: "button", class: "line-main", onclick: () => showCounter(session, card, id)}, h("span", {class: "line-name"}, name || "Counter", uses && h("small", {}, describeUses(uses)))),
		uses ? drawUses({...uses, name: name || "Counter"}, session)
			: max ? h("span", {class: "hint"}, "At most 0")
				: drawStepper({value, key: `counter/${id}`, less: value ? () => set(value - 1) : null, more: () => set(value + 1), ask: () => pAskLeft(name || "Counter", value, Infinity, set)}),
	);
}

/* ----- Favorites ----- */

/** What can be on a card: [kind, title, all there is now as {id, name, draw}]. */
const KINDS = [
	["attack", "Attacks", session => session.sheet.attacks.map(it => ({id: it.id, name: it.name, draw: () => drawAttack(session, it)}))],
	["feature", "Features", session => shownFeatures(session).map(it => ({id: it.id, name: it.name, note: it.from, draw: () => drawFeature(it, session, {isTagged: true})}))],
	["spell", "Spells", session => allSpells(session).map(({spell, source}) => ({id: `${source.id}/${refOf(spell.ent)}`, name: spell.ent.name, note: source.label, draw: () => drawSpellRow(session, spell, source)}))],
	["item", "Items", session => session.sheet.items.map(it => ({id: it.id, name: it.name, draw: () => drawItem(session, it)}))],
];
const isSame = (a, b) => a.kind === b.kind && a.id === b.id;

/** Those on a card that are there now. A weapon that isn't held has no attack, but keeps its place. */
function pinned (session, {pins}) {
	const all = Object.fromEntries(KINDS.map(([kind, , getAll]) => [kind, pins.some(it => it.kind === kind) ? getAll(session) : []]));
	return pins.map(pin => ({pin, thing: all[pin.kind]?.find(it => it.id === pin.id)})).filter(it => it.thing);
}

function pickFavorites (session, cardId) {
	const get = () => session.character.cards.find(it => it.id === cardId);
	const change = fn => session.change(it => changeCard(it, cardId, fn));
	const lists = h("div", {class: "pin-lists"});
	let search = "";
	const drawLists = () => lists.replaceChildren(...KINDS.map(([kind, title, getAll]) => {
		const found = getAll(session).filter(it => it.name.toLowerCase().includes(search));
		return found.length ? h("section", {class: "part"}, h("h3", {}, title), found.map(({id, name, note}) => h("label", {class: "check"},
			h("input", {"type": "checkbox", "checked": get().pins.some(it => isSame(it, {kind, id})), "data-key": `pin/${kind}/${id}`, "onchange": evt => change(card => { card.pins = evt.target.checked ? [...card.pins, {kind, id}] : card.pins.filter(it => !isSame(it, {kind, id})); })}),
			h("span", {class: "line-name"}, name, note && h("small", {}, note)),
		))) : "";
	}));
	const find = searchInput("Search", "", txt => { search = txt; drawLists(); });
	showDetails({
		title: "What is on this card",
		draw: () => {
			const card = get();
			if (!card) return null;
			const now = pinned(session, card);
			const move = (i, to) => change(({pins}) => {
				const [a, b] = [now[i].pin, now[to].pin].map(it => pins.findIndex(own => isSame(own, it)));
				pins.splice(b, 0, ...pins.splice(a, 1));
			});
			drawLists();
			return [
				!!now.length && h("section", {class: "part"}, h("h3", {}, "In this order"), now.map(({pin, thing}, i) => h("div", {class: "line"},
					h("span", {class: "line-name"}, thing.name),
					h("span", {class: "line-tools"},
						iconButton("up", "Up", () => move(i, i - 1), {"disabled": !i, "data-key": `up/${pin.id}`}),
						iconButton("down", "Down", () => move(i, i + 1), {"disabled": i === now.length - 1, "data-key": `down/${pin.id}`}),
						iconButton("close", "Take it off", () => change(own => { own.pins = own.pins.filter(it => !isSame(it, pin)); })),
					),
				))),
				find,
				lists,
			];
		},
	});
}

/* ----- The cards ----- */

/** What each kind is, for the menu that adds one, and how it is drawn: as in cards.js, but with the card as well. */
export const OWN_KINDS = {
	text: {
		title: "Text",
		sign: "feather",
		draw: (session, {id, text}) => areaOf(session, `card/${id}/text`, "Text", text, (it, val) => changeCard(it, id, card => { card.text = val; }), {class: "card-text", placeholder: "Write anything here", rows: Math.max(4, text.split("\n").length + 1)}),
	},
	counters: {
		title: "Counters",
		sign: "list",
		drawActions: (session, card) => h("button", {type: "button", class: "text-button", onclick: () => addCounter(session, card)}, icon("add"), "Add"),
		draw: (session, card) => card.counters.length ? card.counters.map(it => drawCounter(session, card, it)) : h("p", {class: "hint"}, "Count anything: luck, days on the road, favors that you are owed."),
	},
	pins: {
		title: "Favorites",
		sign: "star",
		drawActions: (session, {id}) => h("button", {type: "button", class: "text-button", onclick: () => pickFavorites(session, id)}, icon("edit"), "Choose"),
		draw: (session, card) => {
			const now = pinned(session, card);
			return now.length ? now.map(({thing}) => thing.draw()) : h("p", {class: "hint"}, card.pins.length ? "Nothing on this card is there at the moment." : "Attacks, features, spells and items that you use the most, in one place.");
		},
	},
};

/** A card of the player, as those in cards.js. */
export function ownCard (card) {
	const {title, draw, drawActions} = OWN_KINDS[card.kind];
	return {title, isOwn: true, draw: session => draw(session, card), drawActions: drawActions && (session => drawActions(session, card))};
}
