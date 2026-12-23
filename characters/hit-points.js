import {glyph} from "./view.js";
import {h, pAsk} from "../tools/shared/dom.js";

/** Hit points, of the character and of the creatures it summoned. */

export const DAMAGE = ["damage", [glyph("droplet"), "Damage"], "danger"];
export const HEAL = ["heal", [glyph("heart"), "Heal"], "heal"];

const readNumber = txt => /^\s*[+-]?\d{1,4}\s*$/.test(txt) ? Number(txt) : null;

/**
 * Ask for a number and what to do with it: [button, number], or null. Enter is for damage, which happens most.
 * `read(txt)` is for what else can be typed: it gives null if it can't be read, and `props` are for the input.
 */
export async function pAskAmount (title, buttons, {more = null, read = readNumber, problem = "Enter a number.", ...props} = {}) {
	const input = h("input", {type: "text", inputMode: "numeric", placeholder: "0", ariaLabel: "How many", class: "big-number", autocomplete: "off", ...props});
	const how = await pAsk({
		title,
		class: "question hp-question",
		content: h("div", {}, input, more),
		buttons,
		check: () => read(input.value) == null ? problem : "",
	});
	return how && [how, read(input.value)];
}

export function drawHitPointBar (now, max) {
	const share = max ? now / max : 0;
	const bar = h("div", {class: `hp-bar ${share <= 0.25 ? "is-low" : share <= 0.5 ? "is-half" : ""}`}, h("span"));
	bar.style.setProperty("--share", share);
	return bar;
}
