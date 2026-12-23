import {ABILITIES, SKILLS, sentence} from "../model/rules.js";
import {CONDITIONS, TARGETS} from "../model/bonuses.js";
import {entriesToText, textToEntries} from "../../tools/shared/text.js";
import {h, icon, iconButton, labelled} from "../../tools/shared/dom.js";

/** Fields that change the character while they are filled in: `set(character, value)`. */

/** `number` gives a number, or null if the field is empty or can't be read. */
export function textField (session, key, label, value, set, {number = false, ...props} = {}) {
	const read = txt => !number ? txt : /^\s*-?\d+([.,]\d+)?\s*$/.test(txt) ? Number(txt.replace(",", ".")) : null;
	return labelled(label, h("input", {"type": "text", "value": value ?? "", "data-key": key, "inputMode": number ? "decimal" : "text", ...props, "oninput": evt => session.change(it => set(it, read(evt.target.value)), {key})}));
}

export const areaField = (session, key, label, value, set, props = {}) => labelled(label, h("textarea", {"value": value ?? "", "data-key": key, "rows": 4, ...props, "oninput": evt => session.change(it => set(it, evt.target.value), {key})}), {class: "field is-wide"});

/** The text of an entry, or null if it has tables and the like, which can't be typed. */
export function entriesField (session, key, label, entries, set) {
	const txt = entriesToText(entries);
	return txt === null ? null : areaField(session, key, label, txt, (it, val) => set(it, val.trim() ? textToEntries(val) : []), {placeholder: "A paragraph, or \"- \" in front of each line for a list"});
}

export const selectField = (session, key, label, options, value, set, props = {}) => labelled(label, drawSelect(session, key, label, options, value, set), props);

function drawSelect (session, key, label, options, value, set) {
	const el = h("select", {"ariaLabel": label, "data-key": key, "onchange": () => session.change(it => set(it, options[el.selectedIndex][0]))}, options.map(([id, name]) => h("option", {selected: id === value}, name)));
	return el;
}

export const checkField = (session, key, label, value, set) => h("label", {class: "check"}, h("input", {"type": "checkbox", "checked": !!value, "data-key": key, "onchange": evt => session.change(it => set(it, evt.target.checked))}), label);

const TARGET_OPTIONS = [
	...TARGETS,
	...ABILITIES.map(([id, name]) => [id, name]),
	...ABILITIES.map(([id, name]) => [`save.${id}`, `${name} saves`]),
	...Object.keys(SKILLS).map(id => [`skill.${id}`, sentence(id)]),
];
const CONDITION_OPTIONS = [[undefined, "Always"], ...CONDITIONS.filter(([id]) => id !== "on")];

/** What something adds to the character's numbers. `find(character)` gives what has the `bonuses`. */
export function bonusFields (session, key, bonuses = [], find) {
	const change = fn => session.change(it => {
		const owner = find(it);
		owner.bonuses ??= [];
		fn(owner.bonuses);
		if (!owner.bonuses.length) delete owner.bonuses;
	});
	return h("div", {class: "field is-wide"},
		h("span", {class: "label"}, "Bonuses"),
		bonuses.map((it, i) => h("div", {class: "bonus-row"},
			drawSelect(session, `${key}/${i}/to`, "To", TARGET_OPTIONS, it.to, (character, val) => { find(character).bonuses[i].to = val; }),
			h("input", {"type": "text", "value": `${it.value}`, "ariaLabel": "How much", "title": "A number, or a formula with level, prof and str, dex, con, int, wis or cha", "data-key": `${key}/${i}/value`, "onchange": evt => change(list => { list[i].value = evt.target.value.trim().replace(/^\+/, "") || 0; })}),
			drawSelect(session, `${key}/${i}/when`, "When", CONDITION_OPTIONS, it.when, (character, val) => { find(character).bonuses[i].when = val; }),
			iconButton("remove", "Remove", () => change(list => { list.splice(i, 1); })),
		)),
		h("button", {type: "button", class: "text-button", onclick: () => change(list => { list.push({to: "ac", value: 1}); })}, icon("add"), "Add a bonus"),
	);
}
