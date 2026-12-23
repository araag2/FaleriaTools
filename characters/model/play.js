import {endConcentration, passRounds} from "./lasting.js";
import {logEvent, setRound} from "./round.js";
import {rollDice} from "./dice.js";
import {sentence} from "./rules.js";
import {turnOn} from "./buffs.js";

/** What happens during play. Each function changes a character; `sheet` is its sheet from before. */

const clamp = (value, min, max) => Math.max(min, Math.min(max, value));

/* ----- Hit points ----- */

/** Hit points that are left. */
export const hitPointsOf = (character, sheet) => Math.max(0, sheet.hp.value - character.state.damage);

const NO_SAVES = {passed: 0, failed: 0};

/** Temporary hit points go first. Damage without hit points left is a failed death save, and dropping ends concentration. */
export function takeDamage (character, sheet, amount) {
	const {state} = character;
	const absorbed = Math.min(state.temp, amount);
	const before = hitPointsOf(character, sheet);
	state.temp -= absorbed;
	state.damage = clamp(state.damage + amount - absorbed, 0, Math.max(0, sheet.hp.value));
	if (before === 0 && amount > absorbed) state.deathSaves = {...state.deathSaves, failed: Math.min(3, state.deathSaves.failed + 1)};
	logEvent(character, `${amount} damage taken`);
	if (hitPointsOf(character, sheet) === 0) endConcentration(character);
}

export function heal (character, sheet, amount) {
	const {state} = character;
	state.damage = clamp(Math.min(state.damage, sheet.hp.value) - amount, 0, Math.max(0, sheet.hp.value));
	if (amount <= 0) return;
	state.deathSaves = {...NO_SAVES};
	logEvent(character, `${amount} hit points back`);
}

/** They don't add up: the higher ones count. */
export function gainTemporary (character, amount) {
	character.state.temp = Math.max(character.state.temp, amount);
	logEvent(character, `${amount} temporary hit points`);
}

export function setDeathSaves ({state}, kind, count) { state.deathSaves = {...state.deathSaves, [kind]: clamp(count, 0, 3)}; }

/** A 20 brings the character back with 1 hit point, and a 1 fails twice. */
export function applyDeathSave (character, sheet, roll) {
	const {passed, failed} = character.state.deathSaves;
	if (roll === 20) heal(character, sheet, 1);
	else if (roll >= 10) setDeathSaves(character, "passed", passed + 1);
	else setDeathSaves(character, "failed", failed + (roll === 1 ? 2 : 1));
}

/* ----- Uses, switches and conditions ----- */

/** Set how many uses of something are spent. */
export function setUsed ({state}, {id, max}, count) {
	const used = clamp(count, 0, max);
	if (used) state.uses[id] = used;
	else delete state.uses[id];
}

const toggled = (list, it) => list.includes(it) ? list.filter(other => other !== it) : [...list, it];
/** Turn something on or off, such as Rage. */
export function toggleOn ({state}, id) { state.on = toggled(state.on, id); }
export function toggleCondition (character, name) {
	character.state.conditions = toggled(character.state.conditions, name);
	logEvent(character, character.state.conditions.includes(name) ? sentence(name) : `No longer ${name}`);
}
export function setExhaustion ({state}, level) { state.exhaustion = clamp(level, 0, 6); }

/** Hero dice are given by the DM, and each is added to one roll. */
export function setHeroDice ({state}, left, faces = state.heroDice.faces) { state.heroDice = {left: clamp(left, 0, 99), faces}; }
export function spendHeroDie (character) {
	setHeroDice(character, character.state.heroDice.left - 1);
	logEvent(character, "A hero die spent");
}

/* ----- Spells ----- */

/** Set how many slots of a level are spent, or of the pact slots with the level "pact". */
export function setSlots ({state}, level, max, count) {
	const used = clamp(count, 0, max);
	if (level === "pact") state.pactSlots = used;
	else if (used) state.slots[level] = used;
	else delete state.slots[level];
}

/** The slots a spell can be cast with now: [{level, left, isPact}] */
export function getUsableSlots ({state}, {slots, pact}, spellLevel) {
	const out = slots.map((max, i) => ({level: i + 1, left: max - (state.slots[i + 1] ?? 0), max}));
	if (pact) out.push({level: pact.level, left: pact.count - state.pactSlots, max: pact.count, isPact: true});
	return out.filter(it => it.level >= spellLevel && it.left > 0);
}

/** Cast a spell with a slot (one of the above), with a use of its own, or with neither: a cantrip or a ritual. */
export function castSpell (character, spell, {slot = null, use = null} = {}) {
	if (slot) setSlots(character, slot.isPact ? "pact" : slot.level, slot.max, slot.max - slot.left + 1);
	if (use) setUsed(character, use, (character.state.uses[use.id] ?? 0) + 1);
	if (!spell.duration?.some(it => it.concentration)) return;
	endConcentration(character); // also on the same spell: the new one takes its place
	character.state.concentration = spell.name;
}

/** Turn a buff on, together with the temporary hit points that it gives. */
export function startBuff (character, buff, opts) {
	turnOn(character, buff, opts);
	if (buff.temp) gainTemporary(character, rollDice(buff.temp).total);
}

/* ----- Rounds ----- */

/** The next round of combat begins: what lasts for a number of rounds gets shorter, and what comes back each turn is back. Gives the names of the buffs and creatures that are gone. */
export function nextRound (character, sheet) {
	setRound(character, character.state.combat.round + 1);
	for (const it of allUses(sheet)) if (it.per === "turn") setUsed(character, it, 0);
	return passRounds(character, 1);
}

/* ----- Rests ----- */

/** Which uses come back. Dawn is apart from the long rest, as the items of the books say it. */
const RETURNS = {short: ["turn", "short"], long: ["turn", "short", "long"], dawn: ["day"]};

/** Everything that has uses: features, items, and spells that come with their own. */
export const allUses = sheet => [...sheet.resources, ...sheet.spellcasting.sources.flatMap(it => it.spells).map(it => it.use).filter(it => it?.id)];

export const hitDiceLeft = ({state}, sheet) => Object.entries(sheet.hitDice).map(([faces, max]) => ({faces: Number(faces), max, left: Math.max(0, max - (state.hitDice[faces] ?? 0))})).sort((a, b) => b.faces - a.faces);

/** Spend a hit die to regain hit points. */
export function spendHitDie (character, sheet, faces, healed) {
	character.state.hitDice[faces] = Math.min(sheet.hitDice[faces], (character.state.hitDice[faces] ?? 0) + 1);
	heal(character, sheet, Math.max(0, healed));
}

/** Half of all hit dice come back on a long rest, the largest first. */
function returnHitDice (character, sheet) {
	let count = Math.max(1, Math.floor(Object.values(sheet.hitDice).reduce((a, b) => a + b, 0) / 2));
	for (const {faces, max, left} of hitDiceLeft(character, sheet)) {
		const back = Math.min(count, max - left);
		character.state.hitDice[faces] = max - left - back;
		count -= back;
	}
}

/** Take a "short" or "long" rest, or let the "dawn" pass. Gives the names of what came back. */
export function takeRest (character, sheet, kind, roll = txt => rollDice(txt).total) {
	const {state} = character;
	const back = [];
	const was = {damage: hitPointsOf(character, sheet) < sheet.hp.value, slots: Object.keys(state.slots).length > 0, pact: state.pactSlots > 0, dice: Object.values(state.hitDice).some(Boolean)};
	if (kind === "long") {
		state.damage = 0;
		state.temp = 0;
		state.deathSaves = {...NO_SAVES};
		state.slots = {};
		returnHitDice(character, sheet);
		setExhaustion(character, state.exhaustion - 1);
		for (const it of state.summons.flatMap(it => it.members)) it.damage = 0;
		back.push(was.damage && "Hit points", was.slots && "Spell slots", was.dice && "Hit dice");
	}
	if (kind !== "dawn") {
		state.combat = null;
		state.pactSlots = 0;
		state.on = [];
		endConcentration(character);
		passRounds(character, kind === "long" ? 8 * 600 : 600);
		back.push(was.pact && "Pact slots");
	}
	for (const it of allUses(sheet)) {
		const used = state.uses[it.id];
		if (!used) continue;
		if (RETURNS[kind].includes(it.per)) setUsed(character, it, it.regain ? used - roll(it.regain) : 0);
		else if (kind === "short" && it.short) setUsed(character, it, used - it.short);
		else continue;
		back.push(it.name);
	}
	return back.filter(Boolean);
}

/* ----- Items ----- */

/** From here on, the items are the character's own, instead of following from what was picked. */
export function ownItems (character, sheet) {
	if (character.items) return;
	character.items = structuredClone(sheet.items);
	character.coins = {...sheet.coins};
}

/** Change one of the items: `fn(item, items)`. */
export function changeItem (character, sheet, id, fn) {
	ownItems(character, sheet);
	fn(character.items.find(it => it.id === id), character.items);
}

/** Add an item. More of the same from the books are counted together, unless the item has something of its own to keep track of. */
export function addItem (character, sheet, item) {
	ownItems(character, sheet);
	const same = item.ref && !item.charges && !item.reqAttune && character.items.find(it => it.ref === item.ref && it.name === item.name && !it.isWorn);
	if (same) same.count += item.count;
	else character.items.push(item);
}

export function removeItem (character, sheet, id) {
	ownItems(character, sheet);
	character.items = character.items.filter(it => it.id !== id);
	delete character.state.uses[id];
}

/** Set coins: "12", or "+5" and "-3" to add or take away. */
export function setCoins (character, sheet, coin, txt) {
	const [, sign, number] = /^\s*([+\-−]?)\s*(\d+)\s*$/.exec(txt) ?? [];
	if (!number) return;
	ownItems(character, sheet);
	const now = character.coins[coin] ?? 0;
	character.coins[coin] = Math.max(0, sign ? now + (sign === "+" ? 1 : -1) * Number(number) : Number(number));
}
