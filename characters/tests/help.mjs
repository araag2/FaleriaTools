import {ABILITIES} from "../model/rules.js";
import {books} from "./site.mjs";
import {build} from "../model/build.js";
import {copyItem} from "../model/equipment.js";
import {newCharacter} from "../model/character.js";

/** A character for a test. `scores` are in the usual order, `levels` is {"Fighter|PHB": 3}. */
export function make ({scores = [10, 10, 10, 10, 10, 10], bonus = {}, levels = {}, items = [], ...more}) {
	const out = newCharacter();
	Object.assign(out, more, {items, levels: Object.entries(levels).flatMap(([cls, count]) => Array.from({length: count}, () => ({class: cls})))});
	out.stats = {method: "free", base: Object.fromEntries(ABILITIES.map(([id], i) => [id, scores[i]])), bonus};
	return out;
}

/** An item from the books, worn or held, and attuned to. */
export const worn = ref => ({...copyItem(books.get("item", ref)), isWorn: true, isAttuned: true});

export const sheetOf = character => build(character, books);

/** Pick the first options of every choice, again and again, until there is nothing left to choose. */
export function pickAll (character) {
	for (let i = 0; i < 12; i++) {
		const sheet = sheetOf(character);
		const open = sheet.choices.filter(it => it.missing);
		if (!open.length) return sheet;
		for (const it of open) {
			if (it.kind === "asi") {
				character.picks[it.id] = ["con", "con"];
				continue;
			}
			const options = it.options().map(option => option.value).filter(val => !it.picked.includes(val));
			character.picks[it.id] = [...it.picked, ...options.slice(0, it.missing)];
		}
	}
	return sheetOf(character);
}
