import {h} from "../../tools/shared/dom.js";
import {showNumber} from "../details.js";
import {ABILITIES} from "../model/rules.js";
import {portrait, signed} from "../view.js";
import {openCount} from "./steps.js";

/** What the character is like so far, next to the steps. */
export function drawSummary (session, {open, steps}) {
	const {character, sheet} = session;
	const tile = (label, total, opts) => h("button", {type: "button", class: "tile", onclick: () => showNumber(label, total, opts)}, h("b", {}, opts?.isPlain ? total.value : signed(total.value)), h("span", {}, label));
	const left = steps.map(it => ({...it, count: openCount(it, session)})).filter(it => it.count);
	const warnings = sheet.warnings.filter(it => !it.isOpen);
	return [
		h("div", {class: "summary-head"},
			portrait(character.details.picture, character.name),
			h("div", {}, h("strong", {}, character.name || "Unnamed character"), h("span", {}, sheet.title), h("span", {class: "hint"}, [sheet.race?.name, sheet.background?.name].filter(Boolean).join(" · "))),
		),
		h("div", {class: "tiles"},
			tile("Hit points", sheet.hp, {isPlain: true}),
			tile("Armor class", sheet.ac, {isPlain: true}),
			tile("Initiative", sheet.initiative),
			tile("Speed", sheet.speeds.walk, {isPlain: true}),
		),
		h("div", {class: "mini-stats"}, ABILITIES.map(([id]) => h("div", {}, h("span", {}, id.toUpperCase()), h("b", {}, signed(sheet.abilities[id].mod)), h("small", {}, sheet.abilities[id].score)))),
		left.length
			? h("div", {class: "left"}, h("h2", {}, "Left to choose"), left.map(it => h("button", {type: "button", onclick: () => open(it.id)}, h("span", {}, it.label), h("small", {}, it.count))))
			: h("p", {class: "all-done"}, "Everything is chosen. The character is ready to play."),
		warnings.length && h("div", {class: "warnings"}, warnings.map(it => h("p", {}, it.text))),
	].filter(Boolean);
}
