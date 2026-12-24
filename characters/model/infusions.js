import {end} from "./lasting.js";
import {isMagic, ownItems, splitOff} from "./equipment.js";

/**
 * The infusions of artificers: an item that has one is a magic item for as long as it does.
 * Those that are at work are in `character.state.infused`, the oldest first: {id, ref, item, name, pick}
 *   ref    the infusion that was used ("Enhanced Weapon|TCE"); each can be in one item at a time
 *   item   the id of the item, or null for one that the character doesn't have, such as a friend's. Its name is in `name`
 *   pick   what was chosen with it, such as a damage type
 * The items themselves stay as they are: build.js adds to them what the infusion gives. What each one gives is in classes/infusions.js.
 */

/** "Replicate Magic Item|TCE#bag of holding|dmg": the infusion, and the item it makes. */
export const madeBy = ref => ref.split("#")[1] ?? null;

/** Whether an infusion can go in an item: one that isn't magic already. */
export const canInfuse = ({fits}, item) => !!fits && fits(item) && !isMagic(item);

/** An item with what its infusion adds. `known` are the features of the infusions. */
export function withInfusion (item, infused, known) {
	const at = infused.find(it => it.item === item.id);
	const feature = at && known.find(it => it.infusion && it.ref === at.ref);
	if (!feature?.infusion.gives) return at ? {...item, infusedWith: feature?.name ?? at.name} : item;
	const {gives: {bonuses, attack, ...gives}, pick} = feature.infusion;
	return {
		...item,
		...gives,
		...bonuses && {bonuses: [...item.bonuses ?? [], ...bonuses]},
		...pick && at.pick && {[pick.key]: [...item[pick.key] ?? [], at.pick]},
		...attack && {attack},
		infusedWith: feature.name,
		entries: [...item.entries ?? [], {type: "entries", name: feature.name, entries: feature.entries}],
	};
}

/* ----- In play ----- */

/** Take an infusion back. What it made is gone, an item or a creature, and nobody is attuned to the item any more. */
export function endInfusion (character, id) {
	const {state, items} = character;
	const at = state.infused.find(it => it.id === id);
	state.infused = state.infused.filter(it => it !== at);
	if (at && !at.item) for (const {id: made} of state.summons.filter(it => it.name === at.name)) end(character, made);
	if (!at?.item || !items) return;
	if (madeBy(at.ref)) character.items = items.filter(it => it.id !== at.item);
	else {
		const item = items.find(it => it.id === at.item);
		if (item) item.isAttuned = false;
	}
}

/**
 * Use an infusion: on an `item`, on one that is made for it, or with only a `name` on something the character doesn't have.
 * It ends where it was before, and so does the oldest one if there are too many. Gives the names of the items whose infusion ended for that.
 */
export function infuse (character, sheet, {ref, infusion: {gives}}, {item = null, name = null, pick = null, isNew = false}) {
	ownItems(character, sheet);
	const {state} = character;
	const same = state.infused.find(it => it.ref === ref);
	if (same) endInfusion(character, same.id);
	if (isNew) {
		item = {count: 1, isWorn: false, isAttuned: false, ref: null, entries: [], ...item, id: crypto.randomUUID()};
		character.items.push(item);
	} else if (item) item = splitOff(character, item.id);
	const canAttune = sheet.load.attuned < sheet.load.maxAttuned;
	if (item && (gives?.reqAttune || item.reqAttune) && canAttune) item.isAttuned = true;
	state.infused.push({id: crypto.randomUUID(), ref, item: item?.id ?? null, name: item?.name ?? name, pick});
	const over = state.infused.slice(0, Math.max(0, state.infused.length - sheet.infusions.max));
	for (const it of over) endInfusion(character, it.id);
	return over.map(it => it.name);
}
