import {bubble, h} from "../../tools/shared/dom.js";
import {glyph} from "../view.js";
import {readTyped} from "../model/encounter/outcome.js";
import {rollTyped} from "./result.js";

/** Typing damage, healing or temporary hit points: a small box at the hit points. Enter is for damage, which happens most. */

/** `ids` are those that get it, and `anchor` is what was clicked. */
export function askAmount (session, ids, anchor) {
	bubble(anchor, close => {
		const input = h("input", {type: "text", class: "big-number", placeholder: "14 or 3d6", ariaLabel: "How many", autocomplete: "off"});
		const hint = h("p", {class: "hint"}, "Its type can follow: 14 fire");
		const give = kind => {
			// "+8" is healing, whatever button it is
			const [, sign, txt] = /^\s*([+\-−]?)(.*)$/.exec(input.value);
			const typed = readTyped(txt);
			if (!typed) {
				hint.textContent = "Enter a number, or dice such as 3d6 + 2.";
				hint.classList.add("is-problem");
				return input.focus();
			}
			close();
			rollTyped(session, ids, sign === "+" ? "heal" : kind, typed);
		};
		const button = (kind, sign, label, title) => h("button", {type: "button", class: `button is-${kind}`, title, onclick: () => give(kind)}, glyph(sign), label);
		input.onkeydown = evt => {
			if (evt.key !== "Enter") return;
			evt.preventDefault();
			give("damage");
		};
		return [
			ids.length > 1 && h("strong", {}, `${ids.length} creatures`),
			input,
			h("div", {class: "amount-buttons"},
				button("damage", "droplet", "Damage", "Damage (Enter)"),
				button("heal", "heart", "Heal", "Heal (or type +8 and Enter)"),
				button("temp", "shield", "Temp.", "Temporary hit points"),
			),
			hint,
		];
	}, {class: "amount"});
}
