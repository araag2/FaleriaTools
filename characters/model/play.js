/** What happens during play. Each function changes a character; `sheet` is its sheet from before. */

const clamp = (value, min, max) => Math.max(min, Math.min(max, value));

/** Hit points that are left. */
export const hitPointsOf = (character, sheet) => Math.max(0, sheet.hp.value - character.state.damage);

/** Temporary hit points go first. */
export function takeDamage ({state}, sheet, amount) {
	const absorbed = Math.min(state.temp, amount);
	state.temp -= absorbed;
	state.damage = clamp(state.damage + amount - absorbed, 0, Math.max(0, sheet.hp.value));
}

export function heal ({state}, sheet, amount) {
	state.damage = clamp(Math.min(state.damage, sheet.hp.value) - amount, 0, Math.max(0, sheet.hp.value));
	if (amount > 0) state.deathSaves = {passed: 0, failed: 0};
}

/** They don't add up: the higher ones count. */
export function gainTemporary ({state}, amount) { state.temp = Math.max(state.temp, amount); }

/** Set how many uses of something are spent. */
export function setUsed ({state}, {id, max}, count) {
	const used = clamp(count, 0, max);
	if (used) state.uses[id] = used;
	else delete state.uses[id];
}

/** Turn something on or off, such as Rage. */
export function toggleOn ({state}, id) {
	state.on = state.on.includes(id) ? state.on.filter(it => it !== id) : [...state.on, id];
}

/** From here on, the items are the character's own, instead of following from what was picked. */
export function ownItems (character, sheet) {
	if (character.items) return;
	character.items = structuredClone(sheet.items);
	character.coins = {...sheet.coins};
}

/** Wear or hold an item, or put it away. Only one armor and one shield can be worn. */
export function toggleWorn (character, sheet, id, isSameKind) {
	ownItems(character, sheet);
	const item = character.items.find(it => it.id === id);
	item.isWorn = !item.isWorn;
	if (item.isWorn) for (const it of character.items) if (it !== item && it.isWorn && isSameKind(it, item)) it.isWorn = false;
}
