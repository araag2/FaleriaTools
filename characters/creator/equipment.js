import {h} from "../../tools/shared/dom.js";
import {showEntry} from "../details.js";
import {COINS} from "../model/equipment.js";
import {drawChoice} from "./choice.js";

/** Sets need no title: they say what is in them. */
const isSet = it => it.kind === "equipment" && it.label === "Equipment";

/** The equipment to start with. Once play has started, items are managed on the sheet. */
export function drawEquipment (session) {
	const {character, sheet, books} = session;
	if (character.items) return h("p", {class: "note"}, "This character is already in play, so its items are on the sheet.");
	const choices = sheet.choices.filter(it => it.step === "equipment");
	const coins = COINS.filter(([id]) => sheet.coins[id]).map(([id]) => `${sheet.coins[id]} ${id}`).join(", ");
	return [
		[...new Set(choices.map(it => it.from))].map(from => h("section", {class: "sub-step"},
			h("header", {}, h("h2", {}, from)),
			h("div", {class: "choice-group"}, choices.filter(it => it.from === from).map(it => drawChoice(it, session, {isUntitled: isSet(it)}))),
		)),
		h("section", {class: "sub-step"},
			h("header", {}, h("h2", {}, "What you start with")),
			!books.isLoaded("item") ? h("p", {class: "hint"}, "Loading the items...") : h("div", {class: "item-list"},
				sheet.items.map(it => h("button", {type: "button", onclick: () => showEntry("item", it)}, h("span", {}, it.name), it.count > 1 && h("small", {}, `× ${it.count}`), it.isWorn && h("small", {class: "worn"}, it.dmg1 ? "In hand" : "Worn"))),
				coins && h("div", {class: "coins"}, coins),
				!sheet.items.length && !coins && h("p", {class: "hint"}, "Nothing yet."),
			),
		),
	];
}
