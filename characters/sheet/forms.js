import {ALL_TARGETS, CONDITIONS, describeAmount, readAmount} from "../model/bonuses.js";
import {entriesToText, textToEntries} from "../../tools/shared/text.js";
import {h, icon, iconButton, labelled, weightBoxes} from "../../tools/shared/dom.js";

/** Fields that change the character while they are filled in: `set(character, value)`. */

const readNumber = txt => /^\s*-?\d+([.,]\d+)?\s*$/.test(txt) ? Number(txt.replace(",", ".")) : null;

/** `number` gives a number, or null if the field is empty or can't be read. */
export function textField (session, key, label, value, set, {number = false, ...props} = {}) {
	const read = number ? readNumber : txt => txt;
	return labelled(label, h("input", {"type": "text", "value": value ?? "", "data-key": key, "inputMode": number ? "decimal" : "text", ...props, "oninput": evt => session.change(it => set(it, read(evt.target.value)), {key})}));
}

/** A weight in pounds, or null, that can be typed in lb or kg. */
export const weightField = (session, key, label, value, set) => h("div", {class: "field"}, h("span", {class: "label"}, label), weightBoxes(`${value ?? ""}`, txt => session.change(it => set(it, readNumber(txt)), {key}), {key}));

/** Several lines, without a label next to them. */
export const areaOf = (session, key, label, value, set, props = {}) => h("textarea", {"value": value ?? "", "ariaLabel": label, "data-key": key, "rows": 4, ...props, "oninput": evt => session.change(it => set(it, evt.target.value), {key})});
export const areaField = (session, key, label, ...rest) => labelled(label, areaOf(session, key, label, ...rest), {class: "field is-wide"});

/** The text of an entry, or null if it has tables and the like, which can't be typed. */
export function entriesField (session, key, label, entries, set) {
	const txt = entriesToText(entries);
	if (txt === null) return null;
	const field = areaField(session, key, label, txt, (it, val) => set(it, val.trim() ? textToEntries(val) : []), {placeholder: "A paragraph, or \"- \" in front of each line for a list"});
	if (txt.includes("{@")) field.append(h("small", {class: "hint"}, "Words in {@...} are links, or dice to tap. Leave them as they are, or write plain text instead."));
	return field;
}

export const selectField = (session, key, label, options, value, set, props = {}) => labelled(label, drawSelect(session, key, label, options, value, set), props);

function drawSelect (session, key, label, options, value, set) {
	const el = h("select", {"ariaLabel": label, "data-key": key, "onchange": () => session.change(it => set(it, options[el.selectedIndex][0]))}, options.map(([id, name]) => h("option", {selected: id === value}, name)));
	return el;
}

export const checkField = (session, key, label, value, set) => h("label", {class: "check"}, h("input", {"type": "checkbox", "checked": !!value, "data-key": key, "onchange": evt => session.change(it => set(it, evt.target.checked))}), label);

const CONDITION_OPTIONS = [[undefined, "Always"], ...CONDITIONS.filter(([id]) => id !== "on")];

/** What something adds to the character's numbers. `find(character)` gives what has the `bonuses`. */
export function bonusFields (session, key, bonuses = [], find, label = "Bonuses") {
	const change = fn => session.change(it => {
		const owner = find(it);
		owner.bonuses ??= [];
		fn(owner.bonuses);
		if (!owner.bonuses.length) delete owner.bonuses;
	});
	return h("div", {class: "field is-wide"},
		h("span", {class: "label"}, label),
		bonuses.map((it, i) => h("div", {class: "bonus-row"},
			drawSelect(session, `${key}/${i}/to`, "To", ALL_TARGETS, it.to, (character, val) => { find(character).bonuses[i].to = val; }),
			h("input", {"type": "text", "value": describeAmount(it), "ariaLabel": "How much", "title": "A number, dice such as 1d4, x2, half, advantage, disadvantage, or a formula with level, prof and str, dex, con, int, wis or cha", "data-key": `${key}/${i}/value`, "onchange": evt => change(list => { const {to, when, filter} = list[i]; list[i] = {to, ...readAmount(evt.target.value), ...when && {when}, ...filter && {filter}}; })}),
			drawSelect(session, `${key}/${i}/when`, "When", CONDITION_OPTIONS, it.when, (character, val) => { find(character).bonuses[i].when = val; }),
			iconButton("remove", "Remove", () => change(list => { list.splice(i, 1); })),
		)),
		h("button", {type: "button", class: "text-button", onclick: () => change(list => { list.push({to: "ac", value: 1}); })}, icon("add"), "Add a bonus"),
	);
}
