import {h} from "../../tools/shared/dom.js";
import {drawChoice} from "./choice.js";
import {signed} from "../view.js";

/** The spells, by the class or whatever else they come with. */
export function drawSpells (session) {
	const all = session.sheet.choices.filter(it => it.step === "spells");
	const {sources} = session.sheet.spellcasting;
	return [...new Set(all.map(it => it.from))].map(from => {
		const source = sources.find(it => it.label === from);
		return h("section", {class: "sub-step"},
			h("header", {}, h("h2", {}, from), source && h("span", {class: "hint"}, `Save DC ${source.dc.value} · Spell attack ${signed(source.attack.value)}`)),
			all.filter(it => it.from === from).map(it => drawChoice(it, session)),
		);
	});
}
