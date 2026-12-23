import {RESTS} from "../model/bonuses.js";
import {h} from "../../tools/shared/dom.js";
import {setUsed} from "../model/play.js";

/** What can be used a number of times: tap a point to use it, or an empty one to get it back. */

const FEW = 6;

/** The filled points are left. More than a few become a number with − and +. `set` gets how many are spent. */
export function drawPips (max, used, set, label) {
	if (max === Infinity) return h("span", {class: "hint"}, "No limit");
	const left = Math.max(0, max - used);
	if (max <= FEW) {
		return h("span", {class: "pips", role: "group", ariaLabel: `${label}: ${left} of ${max} left`}, Array.from({length: max}, (_, i) => h("button", {
			"type": "button", "class": "pip", "ariaPressed": `${i < left}`, "title": i < left ? "Use" : "Get back", "ariaLabel": i < left ? "Use" : "Get back", "data-key": `${label}/${i}`, "onclick": () => set(i < left ? used + 1 : used - 1),
		})));
	}
	return drawStepper({value: left, note: `/ ${max}`, key: label, less: left ? () => set(used + 1) : null, more: used ? () => set(used - 1) : null, labels: ["Use one", "Get one back"]});
}

/** A number with − and +. A step that is null can't be taken. */
export function drawStepper ({value, note = "", key, less, more, labels = ["Less", "More"]}) {
	const step = (txt, label, fn) => h("button", {"type": "button", "class": "step-button", "ariaLabel": label, "title": label, "disabled": !fn, "data-key": `${key}/${txt}`, "onclick": fn}, txt);
	return h("span", {class: "counter"}, step("−", labels[0], less), h("b", {}, value), note && h("small", {}, note), step("+", labels[1], more));
}

/** The points of a feature, an item with charges, or a spell with uses of its own. */
export const drawUses = (it, session) => drawPips(it.max, session.character.state.uses[it.id] ?? 0, count => session.change(character => setUsed(character, it, count)), it.name);

/** "d6 · Long rest" */
export const describeUses = ({die, unit, per}) => [die, unit, per === "never" ? "" : per === "day" ? "Back at dawn" : RESTS.find(([id]) => id === per)?.[1]].filter(Boolean).join(" · ");
