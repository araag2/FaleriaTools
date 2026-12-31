import {h} from "../../tools/shared/dom.js";
import {showNumber} from "../details.js";
import {ABILITIES} from "../model/rules.js";
import {feetText, portrait, signed} from "../view.js";
import {openCount} from "./steps.js";
import {showGuide} from "../guide.js";
import {startTour} from "../tour.js";

/** What the character is like so far, next to the steps. */
export function drawSummary (session, {open, steps}) {
	const {character, sheet} = session;
	const tile = (label, get, opts) => h("button", {type: "button", class: "tile", onclick: () => showNumber(session, label, get, opts)}, h("b", {}, opts?.toText ? opts.toText(get(sheet).value) : opts?.isPlain ? get(sheet).value : signed(get(sheet).value)), h("span", {}, label));
	const left = steps.map(it => ({...it, count: openCount(it, session)})).filter(it => it.count);
	const warnings = sheet.warnings.filter(it => !it.isOpen);
	return [
		h("div", {class: "summary-head"},
			portrait(character.details.picture, character.name),
			h("div", {}, h("strong", {}, character.name || "Unnamed character"), h("span", {}, sheet.title), h("span", {class: "hint"}, [sheet.race?.name, sheet.background?.name].filter(Boolean).join(" · "))),
		),
		h("div", {class: "tiles"},
			tile("Hit points", it => it.hp, {isPlain: true}),
			tile("Armor class", it => it.ac, {isPlain: true}),
			tile("Initiative", it => it.initiative),
			tile("Speed", it => it.speeds.walk, {isPlain: true, toText: feetText}),
		),
		h("div", {class: "mini-stats"}, ABILITIES.map(([id]) => h("div", {}, h("span", {}, id.toUpperCase()), h("b", {}, signed(sheet.abilities[id].mod)), h("small", {}, sheet.abilities[id].score)))),
		left.length
			? h("div", {"class": "left", "data-tour": "left"}, h("h2", {}, "Left to choose"), left.map(it => h("button", {type: "button", onclick: () => open(it.id)}, h("span", {}, it.label), h("small", {}, `${it.count} left`))))
			: h("p", {"class": "all-done", "data-tour": "left"}, "Everything is chosen. The character is ready to play."),
		warnings.length && h("div", {class: "warnings"}, warnings.map(it => h("p", {}, it.text))),
		h("button", {type: "button", class: "text-button about-app", onclick: () => showGuide([["Tour of the creator", () => startTour("creator")]])}, "How it works"),
	].filter(Boolean);
}
