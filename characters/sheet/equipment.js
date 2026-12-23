import {SLOTS, isTwoHanded, slotsFor, slotsOf} from "../model/slots.js";
import {SLOT_SIGNS, addItems, attune, dragItem, drawIcon, drawLoad, equipmentOf, isLoading, loading, placeName, putOn, showItem, takeOff, wearersOf} from "./items.js";
import {foldable, glyph, portrait} from "../view.js";
import {h, icon, menuButton} from "../../tools/shared/dom.js";
import {colored} from "../../tools/shared/symbols.js";
import {showNumber} from "../details.js";

/** What the character wears and holds, each in its place, and in the same way what its mounts and companions do. Items are dragged there, or picked from the menu of a place. `wearer` is a creature, or null for the character. */

const LEFT = ["head", "eyes", "neck", "back", "body", "clothes"];
const RIGHT = ["wrists", "hands", "waist", "feet", "ring1", "ring2"];

const carried = ({sheet}) => sheet.items.filter(it => !it.isWorn);
const isIdle = item => !!item.reqAttune && !item.isAttuned;

/** What a click on a place offers: the item that is there, and what else fits. */
function menuOf (session, slot, item, wearer) {
	const slots = slotsOf(wearer);
	const fits = carried(session).filter(it => slotsFor(it, wearer).includes(slot));
	const swap = fits.map(it => [[drawIcon(it), it.name], () => putOn(session, it, slot, wearer)]);
	if (!item) return [...swap, !!swap.length && null, [[icon("add"), "Add items"], () => addItems(session, wearer && {slot, wearer})]].filter(it => it !== false);
	return [
		[[icon("shown"), "Open"], () => showItem(session, item.id)],
		!!item.reqAttune && [[glyph("link"), item.isAttuned ? "End the attunement" : "Attune"], () => attune(session, item)],
		...slotsFor(item, wearer).filter(it => it !== slot && it in slots).map(it => [[icon("open"), `To: ${it === "ring2" ? "Other ring" : slots[it]}`], () => putOn(session, item, it, wearer)]),
		[[icon("close"), wearer ? "Take back" : "Unequip"], () => takeOff(session, item)],
		!!swap.length && null,
		...swap,
	];
}

/** A place for one item. `side` is where the name is. */
function drawSlot (session, slot, {wearer = null, item = equipmentOf(session, wearer)[slot]?.[0], side = "right", isLarge = false, label = slotsOf(wearer)[slot]} = {}) {
	const place = placeName(slot, wearer);
	const box = h("span", {class: `slot-box ${item ? "" : "is-empty"}`}, item ? drawIcon(item) : glyph(SLOT_SIGNS[slot]));
	const el = h("div", {"class": `slot is-${side} ${isLarge ? "is-large" : ""} ${item && isIdle(item) ? "is-idle" : ""}`, "data-drop": place},
		menuButton([box, h("span", {class: "slot-text"}, h("small", {}, label), item && h("strong", {}, item.name, item.count > 1 && ` × ${item.count}`), item && isIdle(item) && h("small", {class: "is-problem"}, "Not attuned"))], () => menuOf(session, slot, item, wearer), {"class": "slot-main", "title": item ? item.name : `${slotsOf(wearer)[slot]}: empty`, "data-key": `slot/${place}/${item?.id ?? ""}`}),
	);
	if (!item) return el;
	colored(el, "rarity", item.rarity);
	return dragItem(el, session, item);
}

/** Main hand and off hand. A weapon that takes both fills both places, held together by a frame. */
function drawHands (session, wearer = null) {
	const isLarge = !wearer;
	const both = equipmentOf(session, wearer).main?.find(isTwoHanded);
	if (!both) return h("div", {class: "doll-hands"}, drawSlot(session, "main", {isLarge, wearer}), drawSlot(session, "off", {isLarge, wearer}));
	return colored(h("div", {class: "doll-hands is-both"},
		drawSlot(session, "main", {isLarge, wearer, label: "Both hands"}),
		h("span", {class: "both-link", title: "A two-handed weapon"}, glyph("link")),
		h("div", {"class": `slot ${isLarge ? "is-large" : ""} is-taken`, "data-drop": placeName("off", wearer)}, menuButton(
			[h("span", {class: "slot-box"}, drawIcon(both)), h("span", {class: "slot-text"}, h("small", {}, SLOTS.off), h("strong", {}, "In use"))],
			() => menuOf(session, "off", null, wearer),
			{"class": "slot-main", "title": `${both.name} takes both hands`, "data-key": `slot/${placeName("off", wearer)}/taken`},
		)),
	), "rarity", both.rarity);
}

/** The three things a character can be attuned to; more than that are shown as too many. */
function drawAttunement (session) {
	const attuned = session.sheet.items.filter(it => it.reqAttune && it.isAttuned);
	const waiting = session.sheet.items.filter(it => it.reqAttune && !it.isAttuned);
	const {maxAttuned} = session.sheet.load;
	const sockets = Array.from({length: Math.max(maxAttuned, attuned.length)}, (_, i) => {
		const item = attuned[i];
		const el = menuButton(item ? drawIcon(item) : glyph("link"), () => item ? [
			[[icon("shown"), "Open"], () => showItem(session, item.id)],
			[[icon("close"), "End the attunement"], () => attune(session, item)],
		] : waiting.length ? waiting.map(it => [[drawIcon(it), it.name], () => attune(session, it)]) : [["Nothing you have needs attunement", () => {}]], {"class": `socket ${item ? "" : "is-empty"} ${i >= maxAttuned ? "is-over-limit" : ""}`, "title": item ? `Attuned to ${item.name}` : "Attune to an item", "data-key": `socket/${i}`});
		return item ? colored(el, "rarity", item.rarity) : el;
	});
	return h("div", {"class": "attunement", "data-drop": "attune"}, h("small", {class: attuned.length > maxAttuned ? "is-problem" : ""}, `Attuned ${attuned.length} of ${maxAttuned}`), h("div", {class: "sockets"}, sockets));
}

/** A place for any number of items. */
const drawMany = (session, slot, list, wearer = null) => h("div", {class: "slot-list"}, list.map(item => drawSlot(session, slot, {item, wearer})));

/** "Other": what has no place of its own. A creature also carries things there. */
function drawOther (session, wearer = null) {
	const {other = []} = equipmentOf(session, wearer);
	const place = placeName("other", wearer);
	const opened = session.ui.openOthers ??= {};
	return h("div", {"class": "slot-group", "data-drop": place}, foldable(SLOTS.other, {
		note: other.length ? `${other.length}` : wearer ? "What else it wears or carries" : "What has no place of its own",
		isOpen: opened[place] ?? !!other.length,
		onToggle: isOpen => { opened[place] = isOpen; },
		draw: () => [
			other.length ? drawMany(session, "other", other, wearer) : !wearer && h("p", {class: "hint"}, "Drag items here that work while you have them on you, such as a stone or a pin."),
			wearer && menuButton([icon("add"), "Put something here"], () => [
				[[icon("add"), "From the books"], () => addItems(session, {slot: "other", wearer})],
				null,
				...carried(session).map(it => [[drawIcon(it), it.name], () => putOn(session, it, "other", wearer)]),
			], {"class": "text-button", "data-key": `add/${place}`}),
		],
	}));
}

/** The places of a mount or a companion, and how much it carries. */
export function drawGear (session, wearer) {
	const {load} = session.sheet.gear[wearer.id];
	return h("div", {class: "gear"},
		wearer.isMount ? h("div", {class: "gear-slots"}, Object.keys(slotsOf(wearer)).filter(it => it !== "other").map(it => drawSlot(session, it, {wearer}))) : [drawSlot(session, "body", {wearer}), drawHands(session, wearer)],
		drawOther(session, wearer),
		!!load.weight && drawLoad(load),
	);
}

/** On the Items tab, so that things can be dragged from the inventory to those that have something. */
const wearing = session => wearersOf(session).filter(it => it.isMount || session.character.items?.some(({wearer}) => wearer === it.id));
export const companions = {
	title: "Mounts and companions",
	isShown: session => !!wearing(session).length,
	draw: session => wearing(session).map(it => h("div", {class: "part"}, h("h3", {}, h("button", {type: "button", title: "Show it", onclick: () => session.look(view => { view.tab = "summons"; })}, it.name)), drawGear(session, it))),
};

export const equipment = {
	title: "Equipment",
	draw: session => {
		if (isLoading(session)) return loading();
		const {character, sheet} = session;
		const {ready = []} = sheet.equipment;
		const column = (side, slots) => h("div", {class: "doll-side"}, slots.map(it => drawSlot(session, it, {side})));
		return [
			h("div", {class: "doll"},
				column("right", LEFT),
				h("div", {class: "doll-middle"},
					portrait(character.details.picture, character.name),
					h("button", {type: "button", class: "doll-ac", title: "Armor class: where it comes from", onclick: () => showNumber(session, "Armor class", it => it.ac, {isPlain: true, key: "ac"})}, glyph("shield-halved"), h("b", {}, sheet.ac.value)),
					drawAttunement(session),
				),
				column("left", RIGHT),
			),
			drawHands(session),
			h("div", {"class": "slot-group", "data-drop": "ready"}, h("h3", {}, SLOTS.ready), ready.length ? drawMany(session, "ready", ready) : h("p", {class: "hint"}, "More weapons to fight with, without unpacking them first.")),
			drawOther(session),
			h("p", {class: "hint"}, "Drag items here, or tap a place. On a phone, hold an item to drag it."),
		];
	},
};
