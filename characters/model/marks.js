import {isWeapon, matchesWeapon, ownItems} from "./equipment.js";
import {splitOff} from "./infusions.js";

/**
 * Weapons that a feature works with, because the character picked them: a hex weapon, a pact weapon, a bonded weapon.
 * Which ones is in `character.state.marks`, by the id of the mark: {hex: [item ids]}. As long as nothing is picked, a mark that is `isAutomatic`
 * goes to the first weapon at hand that it can go to, so that the numbers are right without doing anything.
 */

/** The marks of the character's features: {id, label, count, filters, isAutomatic}. A feature can widen what the mark of another one can go to. */
export function readMarks (features) {
	const all = features.filter(it => it.marks).map(it => it.marks);
	return all.filter(it => it.label).map(({filter, ...it}) => ({...it, filters: all.filter(({id}) => id === it.id).flatMap(own => own.filter ?? [])}));
}

export const canMark = ({filters}, item) => isWeapon(item) && (!filters.length || matchesWeapon(item, filters));

/** Put the marks on the weapons, as `item.marks`: those that were picked, and those of the kinds in `kinds`, {kensei: ["longsword"]}. */
export function addMarks (items, held, marks, picked, {kinds, kindOf}) {
	const add = (item, id) => { item.marks = [...item.marks ?? [], id]; };
	for (const mark of marks) {
		const own = (picked[mark.id] ?? []).map(id => items.find(it => it.id === id)).filter(Boolean);
		const [usual] = mark.isAutomatic && !own.length ? held.filter(it => canMark(mark, it)) : [];
		for (const it of usual ? [usual] : own) add(it, mark.id);
	}
	for (const [id, names] of Object.entries(kinds)) for (const it of items.filter(isWeapon)) if (names.includes(kindOf(it))) add(it, id);
}

/** Pick a weapon for a mark, or take it back. With too many, the oldest one makes room. */
export function toggleMark (character, sheet, {id, count}, itemId) {
	ownItems(character, sheet);
	const {marks} = character.state;
	const now = sheet.items.filter(it => it.marks?.includes(id)).map(it => it.id);
	const picked = marks[id]?.filter(it => now.includes(it)) ?? [];
	if (picked.includes(itemId)) marks[id] = picked.filter(it => it !== itemId);
	else marks[id] = [...picked, splitOff(character, itemId).id].slice(-count);
}
