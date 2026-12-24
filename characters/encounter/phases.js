import {beginPhase, leavePhase, nextPhase} from "../model/encounter/phases.js";
import {glyph} from "../view.js";
import {h} from "../../tools/shared/dom.js";

/** What a boss does once it is hurt enough: they begin by themselves, or when the DM says so. */
export function drawPhases (session, fighter) {
	const {id, phases} = fighter;
	const now = phases.findLast(it => it.isBegun);
	const next = nextPhase(fighter);
	const button = (label, title, fn) => h("button", {"type": "button", "class": "text-button", title, "data-key": `${id}/phase/${label}`, "onclick": () => session.change(it => fn(it))}, label);
	return h("ol", {class: "phases"}, phases.map(it => h("li", {class: it === now ? "is-now" : ""},
		glyph(it.isBegun ? "flag" : "hourglass-half"),
		h("span", {}, h("strong", {}, it.name), [it.isBegun ? it === now ? "now" : "over" : it.at ? `at ${it.at} hit points` : "instead of dropping", !it.isBegun && it.hp && `then has ${it.hp}`].filter(Boolean).join(", ")),
		it === next ? button("Begin now", "Begin it, whatever its hit points are", file => beginPhase(file, session.table, session.fighter(id))) : it === now && button("Not yet", "As if it hadn't begun. Its hit points stay as they are", file => leavePhase(file, session.fighter(id))),
		!!it.note && h("p", {}, it.note),
	)));
}
