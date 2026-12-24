import {ENOUGH, setDeath} from "../model/encounter/death.js";
import {glyph} from "../view.js";
import {h} from "../../tools/shared/dom.js";

/** The death saves of a character at 0 hit points: the player rolls, the DM ticks them off. Healing ends them by itself. */
export function drawDeath (session, {id, death: {passed, failed}, isStable, isDead}) {
	const set = (kind, count) => session.change(it => setDeath(it, session.table, id, kind, count));
	if (isDead || isStable) {
		return h("span", {class: `death ${isStable ? "is-stable" : ""}`},
			h("span", {}, glyph(isDead ? "skull" : "heart-pulse"), isDead ? "Dead" : "Stable"),
			h("button", {"type": "button", "title": "Take the last one back", "data-key": `${id}/death/back`, "onclick": () => set(isDead ? "failed" : "passed", ENOUGH - 1)}, "Not yet"),
		);
	}
	const draw = (kind, sign, label, count) => h("span", {class: `is-${kind}`, role: "group", ariaLabel: `${label}: ${count}`}, glyph(sign), h("span", {class: "pips"}, Array.from({length: ENOUGH}, (_, i) => h("button", {
		"type": "button", "class": "pip", "ariaPressed": `${i < count}`, "title": label, "ariaLabel": label, "data-key": `${id}/${kind}/${i}`, "onclick": () => set(kind, i < count ? i : i + 1),
	}))));
	return h("span", {class: "death", title: "Death saves"}, h("span", {class: "death-name"}, "Death saves"), draw("passed", "check", "Passed", passed), draw("failed", "xmark", "Failed", failed));
}
