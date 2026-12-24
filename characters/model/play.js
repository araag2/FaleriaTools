import {end, endConcentration, passRounds} from "./lasting.js";
import {ownItems} from "./equipment.js";
import {logEvent, setRound, startCombat} from "./round.js";
import {rollDice} from "./dice.js";
import {FIRST_RARE_LEVEL, POINT_COSTS, sentence} from "./rules.js";
import {POINTS_ID, costOf} from "./spellcasting.js";
import {formOf} from "./shape.js";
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

/** A 20 on the die brings the character back with 1 hit point, and a 1 fails twice. Otherwise the total counts, with a hero die. */
export function applyDeathSave (character, sheet, roll, total = roll) {
	const {passed, failed} = character.state.deathSaves;
	if (roll === 20) heal(character, sheet, 1);
	else if (roll > 1 && total >= 10) setDeathSaves(character, "passed", passed + 1);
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
/** Turn a feature on or off, such as Rage. Of those with the same `group`, only one is on. */
export function toggleOn ({state}, {features}, id) {
	const {group} = features.find(it => it.id === id) ?? {};
	const others = group ? features.filter(it => it.group === group && it.id !== id).map(it => it.id) : [];
	state.on = toggled(state.on.filter(it => !others.includes(it)), id);
}
/** Turn off what doesn't last any longer. */
const endSwitches = ({state}, {features}, isOver) => { state.on = state.on.filter(id => !isOver(features.find(it => it.id === id)?.lasts)); };

/** How much is left of something with uses, by its id. */
export const leftOf = ({state}, {resources}, id) => {
	const max = resources.find(it => it.id === id)?.max ?? 0;
	return Math.max(0, max - (state.uses[id] ?? 0));
};
const hasUses = (sheet, id) => sheet.resources.some(it => it.id === id);
/** The slots that a feature can use up: {slot: 2} is one of level 2 or higher, and with `isPact` only those of a warlock. */
export const slotsFor = (character, sheet, {slot, isPact = false}) => getUsableSlots(character, sheet.spellcasting, slot).filter(it => !isPact || it.isPact);
/** A pool that is empty can have a way to get another use, such as Wild Shape for a spell slot. */
const renewalOf = (character, sheet, {id, amount}) => amount === 1 && !leftOf(character, sheet, id) ? sheet.features.find(it => it.id === id)?.renews : null;
const canPay = (character, sheet, cost) => {
	if (cost.slot) return slotsFor(character, sheet, cost).length > 0;
	const renewal = renewalOf(character, sheet, cost);
	return leftOf(character, sheet, cost.id) >= cost.amount || (!!renewal && canPay(character, sheet, renewal));
};
/** Whether it only takes the place of another of its group, for which the cost was paid already. */
const isSwapping = ({state}, {features}, {id, group, swapsFreely}) => !!swapsFreely && features.some(it => it.group === group && it.id !== id && state.on.includes(it.id));
/** Whether using a feature now costs a spell slot or points, as its uses are gone. */
export const isRenewing = (character, sheet, {id, renews}) => !!renews && hasUses(sheet, id) && !leftOf(character, sheet, id);
/** Whether there is enough left to use a feature: of its own uses, and of the points that it spends. */
export const canUse = (character, sheet, feature) => isSwapping(character, sheet, feature) || canAfford(character, sheet, feature);
const canAfford = (character, sheet, {id, spends, renews}) => (!hasUses(sheet, id) || leftOf(character, sheet, id) > 0 || (!!renews && canPay(character, sheet, renews))) && (!spends || canPay(character, sheet, spends));
/** Spend some of something with uses, or get it back with less than 0. */
export function spend (character, sheet, id, amount) {
	const uses = sheet.resources.find(it => it.id === id);
	if (uses) setUsed(character, uses, (character.state.uses[id] ?? 0) + amount);
}

/** The lowest slot that will do, or points. */
function pay (character, sheet, cost) {
	const renewal = cost.slot ? null : renewalOf(character, sheet, cost);
	if (cost.slot) spendSlot(character, slotsFor(character, sheet, cost)[0]);
	else if (renewal) pay(character, sheet, renewal);
	else spend(character, sheet, cost.id, cost.amount);
}

/** Use a feature: it is turned on or off, and what it costs is spent. Some give something back at once. */
export function applyFeature (character, sheet, feature) {
	const {id, isSwitch, spends, renews, gives} = feature;
	const {state} = character;
	const wasOn = state.on.includes(id) || isSwapping(character, sheet, feature);
	if (isSwitch) toggleOn(character, sheet, id);
	if (wasOn) return;
	if (isRenewing(character, sheet, {id, renews})) pay(character, sheet, renews);
	else spend(character, sheet, id, 1);
	if (spends) pay(character, sheet, spends);
	if (gives === "action") delete state.combat?.spent.action;
	else if (gives === "pact") state.pactSlots = 0;
	else for (const it of sheet.resources) if (it.pool?.includes(gives)) setUsed(character, it, 0);
}

/** Turn into a creature, as readCreature gives it. `form` is what the feature says about it, if it comes from one: {temporary, hours, ac}. */
export function takeForm (character, creature, {temporary = 0, hours = null, ac = 0} = {}) {
	leaveForm(character);
	character.state.summons.push({...structuredClone(creature), id: crypto.randomUUID(), ac: Math.max(creature.ac, ac), members: [], spell: null, left: hours && Math.floor(hours) * 600, isMine: false, isMount: false, isForm: true});
	logEvent(character, `In the form of ${creature.name}`);
	if (temporary) gainTemporary(character, temporary);
}
export function leaveForm (character) {
	const form = formOf(character);
	if (form) end(character, form.id);
}

export function toggleCondition (character, name) {
	character.state.conditions = toggled(character.state.conditions, name);
	logEvent(character, character.state.conditions.includes(name) ? sentence(name) : `No longer ${name}`);
}
export function setExhaustion ({state}, level) { state.exhaustion = clamp(level, 0, 6); }

/** Hero dice are d6s that the DM gives, like inspiration. Each is added to one d20 roll. */
export const HERO_DIE = "1d6";
export function setHeroDice ({state}, count) { state.heroDice = clamp(count, 0, 99); }
export function spendHeroDie (character) {
	setHeroDice(character, character.state.heroDice - 1);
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

/** The slots a spell can be cast with now: [{level, left, isPact}]. With points instead of slots, `cost` is what one of that level takes. */
export function getUsableSlots ({state}, {slots, points, highest, pact}, spellLevel) {
	const out = slots.map((max, i) => ({level: i + 1, left: max - (state.slots[i + 1] ?? 0), max}));
	if (points) {
		const left = points.max - (state.uses[POINTS_ID] ?? 0);
		for (let level = 1; level <= highest; level++) {
			const {cost, isRare} = costOf(level);
			out.push({level, cost, points, left: isRare && state.slots[level] ? 0 : Math.floor(left / cost), max: 1});
		}
	}
	if (pact) out.push({level: pact.level, left: pact.count - state.pactSlots, max: pact.count, isPact: true});
	return out.filter(it => it.level >= spellLevel && it.left > 0);
}

function spendSlot (character, slot) {
	if (slot.cost) {
		setUsed(character, slot.points, (character.state.uses[POINTS_ID] ?? 0) + slot.cost);
		// Only one of each high level until the next long rest
		if (slot.level >= FIRST_RARE_LEVEL) setSlots(character, slot.level, 1, 1);
	} else setSlots(character, slot.isPact ? "pact" : slot.level, slot.max, slot.max - slot.left + 1);
}
/** Cast a spell with a slot (one of the above), with a use of its own, or with neither: a cantrip or a ritual. */
export function castSpell (character, spell, {slot = null, use = null} = {}) {
	if (slot) spendSlot(character, slot);
	if (use) setUsed(character, use, (character.state.uses[use.id] ?? 0) + 1);
	if (!spell.duration?.some(it => it.concentration)) return;
	endConcentration(character); // also on the same spell: the new one takes its place
	character.state.concentration = spell.name;
}

/** The levels of which slots are spent, up to one that can be made or recovered: [{level, spent, cost}] */
export const spentSlots = ({state}, highest = 5) => Object.entries(state.slots).map(([level, spent]) => ({level: Number(level), spent, cost: POINT_COSTS[level]})).filter(it => it.spent > 0 && it.level <= highest);
/** Get a slot back. */
export function recoverSlot ({state}, level) { setSlots({state}, level, state.slots[level], state.slots[level] - 1); }
/** Turn points into a slot that was spent, or a slot into as many points as its level. `id` is where the points are. */
export function slotFromPoints (character, sheet, id, level) {
	recoverSlot(character, level);
	spend(character, sheet, id, POINT_COSTS[level]);
}
export function pointsFromSlot (character, sheet, id, level) {
	setSlots(character, level, sheet.spellcasting.slots[level - 1], (character.state.slots[level] ?? 0) + 1);
	spend(character, sheet, id, -level);
}

/** Turn a buff on, together with the temporary hit points that it gives. */
export function startBuff (character, buff, opts) {
	turnOn(character, buff, opts);
	if (buff.temp) gainTemporary(character, rollDice(buff.temp).total);
}

/* ----- Rounds ----- */

/** Combat begins, if it hasn't yet. Rolling initiative gives some uses back to those who have nothing left (`atInitiative`). */
export function enterCombat (character, sheet) {
	if (character.state.combat) return;
	startCombat(character);
	for (const {id, name, atInitiative} of sheet.features) {
		const missing = atInitiative - leftOf(character, sheet, id);
		if (!(missing > 0)) continue;
		spend(character, sheet, id, -missing);
		logEvent(character, `${name}: ${missing} back`);
	}
}

/** The next round of combat begins: what lasts for a number of rounds gets shorter, and what comes back each turn is back. Gives the names of the buffs and creatures that are gone. */
export function nextRound (character, sheet) {
	setRound(character, character.state.combat.round + 1);
	for (const it of allUses(sheet)) if (it.per === "turn") setUsed(character, it, 0);
	endSwitches(character, sheet, lasts => lasts === "turn");
	return passRounds(character, 1);
}

/* ----- Rests ----- */

/** Which uses come back. Dawn is apart from the long rest, as the items of the books say it. */
const RETURNS = {short: ["turn", "short"], long: ["turn", "short", "long"], dawn: ["day"]};

/** Everything that has uses: features, items, and spells that come with their own. */
export const allUses = sheet => {
	const all = [...sheet.resources, ...sheet.spellcasting.sources.flatMap(it => it.spells).map(it => it.use).filter(it => it?.id)];
	return all.filter((it, i) => all.findIndex(other => other.id === it.id) === i);
};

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
		back.push(was.damage && "Hit points", was.slots && !sheet.spellcasting.points && "Spell slots", was.dice && "Hit dice");
	}
	if (kind !== "dawn") {
		state.combat = null;
		state.pactSlots = 0;
		endSwitches(character, sheet, lasts => lasts !== "always");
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

/** Change one of the items: `fn(item, items)`. */
export function changeItem (character, sheet, id, fn) {
	ownItems(character, sheet);
	fn(character.items.find(it => it.id === id), character.items);
}

/** Add an item. More of the same from the books are counted together, unless the item has something of its own to keep track of. */
export function addItem (character, sheet, item) {
	ownItems(character, sheet);
	const isPicked = id => Object.values(character.state.marks).some(it => it.includes(id)) || character.state.infused.some(it => it.item === id);
	const same = item.ref && !item.charges && !item.reqAttune && character.items.find(it => it.ref === item.ref && it.name === item.name && !it.isWorn && !isPicked(it.id));
	if (same) same.count += item.count;
	else character.items.push(item);
}

export function removeItem (character, sheet, id) {
	ownItems(character, sheet);
	character.items = character.items.filter(it => it.id !== id);
	character.state.infused = character.state.infused.filter(it => it.item !== id);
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
