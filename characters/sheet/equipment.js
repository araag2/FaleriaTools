import {SLOTS, isTwoHanded, slotsFor} from "../model/slots.js";
import {SLOT_SIGNS, addItems, attune, dragItem, drawIcon, isLoading, loading, putOn, showItem, takeOff} from "./items.js";
import {foldable, glyph, portrait} from "../view.js";
import {h, icon, menuButton} from "../../tools/shared/dom.js";
import {MAX_ATTUNED} from "../model/equipment.js";
import {colored} from "../../tools/shared/symbols.js";
import {showNumber} from "../details.js";

/** What the character wears and holds, each in its place. Items are dragged there, or picked from the menu of a place. */

const LEFT = ["head", "eyes", "neck", "back", "body", "clothes"];
const RIGHT = ["wrists", "hands", "waist", "feet", "ring1", "ring2"];

const carried = ({sheet}) => sheet.items.filter(it => !it.isWorn);
const isIdle = item => !!item.reqAttune && !item.isAttuned;

/** What a click on a place offers: the item that is there, and what else fits. */
function menuOf (session, slot, item) {
	const fits = carried(session).filter(it => slotsFor(it).includes(slot));
	const swap = fits.map(it => [[drawIcon(it), it.name], () => putOn(session, it, slot)]);
	if (!item) return [...swap, !!swap.length && null, [[icon("add"), "Add items"], () => addItems(session)]].filter(it => it !== false);
	return [
		[[icon("shown"), "Open"], () => showItem(session, item.id)],
		!!item.reqAttune && [[glyph("link"), item.isAttuned ? "End the attunement" : "Attune"], () => attune(session, item)],
		...slotsFor(item).filter(it => it !== slot && slot in SLOTS).map(it => [[icon("open"), `To: ${nameOf(it)}`], () => putOn(session, item, it)]),
		[[icon("close"), "Unequip"], () => takeOff(session, item)],
		!!swap.length && null,
		...swap,
	];
}
const nameOf = slot => slot === "ring2" ? "Other ring" : SLOTS[slot];

/** A place for one item. `side` is where the name is. */
function drawSlot (session, slot, {item = session.sheet.equipment[slot]?.[0], side = "right", isLarge = false, label = SLOTS[slot]} = {}) {
	const box = h("span", {class: `slot-box ${item ? "" : "is-empty"}`}, item ? drawIcon(item) : glyph(SLOT_SIGNS[slot]));
	const el = h("div", {"class": `slot is-${side} ${isLarge ? "is-large" : ""} ${item && isIdle(item) ? "is-idle" : ""}`, "data-drop": slot},
		menuButton([box, h("span", {class: "slot-text"}, h("small", {}, label), item && h("strong", {}, item.name), item && isIdle(item) && h("small", {class: "is-problem"}, "Not attuned"))], () => menuOf(session, slot, item), {"class": "slot-main", "title": item ? item.name : `${SLOTS[slot]}: empty`, "data-key": `slot/${slot}/${item?.id ?? ""}`}),
	);
	if (!item) return el;
	colored(el, "rarity", item.rarity);
	return dragItem(el, session, item);
}

/** Main hand and off hand. A weapon that takes both fills both places, held together by a frame. */
function drawHands (session) {
	const both = session.sheet.equipment.main?.find(isTwoHanded);
	if (!both) return h("div", {class: "doll-hands"}, drawSlot(session, "main", {isLarge: true}), drawSlot(session, "off", {isLarge: true}));
	return colored(h("div", {class: "doll-hands is-both"},
		drawSlot(session, "main", {isLarge: true, label: "Both hands"}),
		h("span", {class: "both-link", title: "A two-handed weapon"}, glyph("link")),
		h("div", {"class": "slot is-large is-taken", "data-drop": "off"}, menuButton(
			[h("span", {class: "slot-box"}, drawIcon(both)), h("span", {class: "slot-text"}, h("small", {}, SLOTS.off), h("strong", {}, "In use"))],
			() => menuOf(session, "off", null),
			{"class": "slot-main", "title": `${both.name} takes both hands`, "data-key": "slot/off/taken"},
		)),
	), "rarity", both.rarity);
}

/** The three things a character can be attuned to; more than that are shown as too many. */
function drawAttunement (session) {
	const attuned = session.sheet.items.filter(it => it.isAttuned);
	const waiting = session.sheet.items.filter(it => it.reqAttune && !it.isAttuned);
	const sockets = Array.from({length: Math.max(MAX_ATTUNED, attuned.length)}, (_, i) => {
		const item = attuned[i];
		const el = menuButton(item ? drawIcon(item) : glyph("link"), () => item ? [
			[[icon("shown"), "Open"], () => showItem(session, item.id)],
			[[icon("close"), "End the attunement"], () => attune(session, item)],
		] : waiting.length ? waiting.map(it => [[drawIcon(it), it.name], () => attune(session, it)]) : [["Nothing you have needs attunement", () => {}]], {"class": `socket ${item ? "" : "is-empty"} ${i >= MAX_ATTUNED ? "is-over-limit" : ""}`, "title": item ? `Attuned to ${item.name}` : "Attune to an item", "data-key": `socket/${i}`});
		return item ? colored(el, "rarity", item.rarity) : el;
	});
	return h("div", {"class": "attunement", "data-drop": "attune"}, h("small", {class: attuned.length > MAX_ATTUNED ? "is-problem" : ""}, `Attuned ${attuned.length} of ${MAX_ATTUNED}`), h("div", {class: "sockets"}, sockets));
}

/** A place for any number of items. */
const drawMany = (session, slot, list) => h("div", {class: "slot-list"}, list.map(item => drawSlot(session, slot, {item})));

export const equipment = {
	title: "Equipment",
	draw: session => {
		if (isLoading(session)) return loading();
		const {character, sheet} = session;
		const {ready = [], other = []} = sheet.equipment;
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
			h("div", {"class": "slot-group", "data-drop": "other"}, foldable(SLOTS.other, {
				note: other.length ? `${other.length}` : "What has no place of its own",
				isOpen: session.ui.isOtherOpen ?? !!other.length,
				onToggle: isOpen => { session.ui.isOtherOpen = isOpen; },
				draw: () => other.length ? drawMany(session, "other", other) : h("p", {class: "hint"}, "Drag items here that work while you have them on you, such as a stone or a pin."),
			})),
			h("p", {class: "hint"}, "Drag items here, or tap a place. On a phone, hold an item to drag it."),
		];
	},
};
