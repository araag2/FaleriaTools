import {glyph} from "./view.js";
import {h, pAsk} from "../tools/shared/dom.js";

/** Hit points, of the character and of the creatures it summoned. */

export const DAMAGE = ["damage", [glyph("droplet"), "Damage"], "danger"];
export const HEAL = ["heal", [glyph("heart"), "Heal"], "heal"];

const readNumber = txt => /^\s*[+-]?\d{1,4}\s*$/.test(txt) ? Number(txt) : null;

/** Ask for a number and what to do with it: [button, number], or null. Enter is for damage, which happens most. */
export async function pAskAmount (title, buttons, {more = null} = {}) {
	const input = h("input", {type: "text", inputMode: "numeric", placeholder: "0", ariaLabel: "How many", class: "big-number", autocomplete: "off"});
	const how = await pAsk({
		title,
		class: "question hp-question",
		content: h("div", {}, input, more),
		buttons,
		check: () => readNumber(input.value) == null ? "Enter a number." : "",
	});
	return how && [how, readNumber(input.value)];
}

/** `marks` are numbers of hit points at which something happens. */
export function drawHitPointBar (now, max, marks = []) {
	const share = max ? now / max : 0;
	const bar = h("div", {class: `hp-bar ${share <= 0.25 ? "is-low" : share <= 0.5 ? "is-half" : ""}`}, h("span"), marks.map(it => {
		const mark = h("i", {});
		mark.style.left = `${it / max * 100}%`;
		return mark;
	}));
	bar.style.setProperty("--share", share);
	return bar;
}
