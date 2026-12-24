import {RESTS} from "./model/bonuses.js";
import {h, pAskText} from "../tools/shared/dom.js";
import {setUsed} from "./model/play.js";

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
	return drawStepper({value: left, note: `/ ${max}`, key: label, less: left ? () => set(used + 1) : null, more: used ? () => set(used - 1) : null, labels: ["Use one", "Get one back"], ask: () => pAskLeft(label, left, max, to => set(max - to))});
}

/** Type how many are left, or "-20" and "+5" for how many go and come. */
export async function pAskLeft (title, left, max, set) {
	const [, sign, number] = /^([+\-−]?)\s*(\d+)$/.exec(await pAskText({title, label: "How many are left", text: "Or type -20 to spend 20, and +5 to get 5 back.", value: `${left}`}) ?? "") ?? [];
	if (!number) return;
	const to = sign ? left + (sign === "+" ? 1 : -1) * Number(number) : Number(number);
	set(Math.max(0, Math.min(max, to)));
}

/** A number with − and +. A step that is null can't be taken. With `ask`, the number can be typed. */
export function drawStepper ({value, note = "", key, less, more, labels = ["Less", "More"], ask = null}) {
	const step = (txt, label, fn) => h("button", {"type": "button", "class": "step-button", "ariaLabel": label, "title": label, "disabled": !fn, "data-key": `${key}/${txt}`, "onclick": fn}, txt);
	return h("span", {class: "counter"}, step("−", labels[0], less), ask ? h("button", {"type": "button", "class": "count", "title": "Type a number", "data-key": `${key}/ask`, "onclick": ask}, h("b", {}, value)) : h("b", {}, value), note && h("small", {}, note), step("+", labels[1], more));
}

/** How many of something to add, from 1 up: `el` shows it, `get()` gives it, and `set(1)` starts over. */
export function makeCounter (key) {
	const el = h("span", {});
	let count = 1;
	const set = to => {
		count = to;
		el.replaceChildren(drawStepper({value: count, key, less: count > 1 ? () => set(count - 1) : null, more: () => set(count + 1), labels: ["One less", "One more"]}));
	};
	set(1);
	return {el, set, get: () => count};
}

/** The points of a feature, an item with charges, or a spell with uses of its own. */
export const drawUses = (it, session) => drawPips(it.max, session.character.state.uses[it.id] ?? 0, count => session.change(character => setUsed(character, it, count)), it.name);

/** "d6 · Long rest" */
export const describeUses = ({die, unit, per}) => [die, unit, per === "never" ? "" : per === "day" ? "Back at dawn" : RESTS.find(([id]) => id === per)?.[1]].filter(Boolean).join(" · ");
