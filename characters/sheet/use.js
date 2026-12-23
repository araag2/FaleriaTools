import {act, startCombat} from "../model/round.js";
import {applyFeature, canUse, gainTemporary, heal} from "../model/play.js";
import {h, toast} from "../../tools/shared/dom.js";
import {rollAmount, rollTotal} from "../rolls.js";

/** Doing something in play: it changes the character, and in combat it uses the action and goes to the log. */

/** On the Round tab, doing something starts the combat. */
export const isInCombat = ({character}) => !!character.state.combat || character.view.tab === "round";
const isRollOff = ({character}) => !!character.view.isRollOff;

/** `unit` is what it takes, such as "bonus", and `fn(character)` what else changes. */
export function use (session, {unit, name, note}, fn = null) {
	if (!fn && !isInCombat(session)) return;
	session.change(it => {
		if (isInCombat(session) && !it.state.combat) startCombat(it);
		act(it, {unit, name, note});
		fn?.(it);
	});
}

/* ----- Attacks ----- */

/** Roll to hit; the damage can follow. */
export function attack (session, id, {unit = null} = {}) {
	const {name, unit: usual, hit, critical} = attackOf(session, id);
	use(session, {unit: unit ?? usual, name});
	if (!isRollOff(session)) rollTotal(session, name, hit, {bestFrom: critical.from, next: {label: "Damage", fn: isCritical => rollDamage(session, id, {isCritical})}});
}
const attackOf = ({sheet}, id) => sheet.attacks.find(it => it.id === id);

/** The damage of an attack, and what can come on top of it: Sneak Attack and the like. A versatile weapon can also be held with both hands. */
export function rollDamage (session, id, {isCritical = false, isBoth = false} = {}) {
	const {name, dice, twoHanded, damageType, extras, critical} = attackOf(session, id);
	rollAmount(session, name, isBoth ? twoHanded : dice, {type: damageType,
		isCritical,
		more: isCritical ? critical.dice : null,
		actions: [
			...twoHanded && !isBoth ? [["With two hands", () => rollDamage(session, id, {isCritical, isBoth: true})]] : [],
			...extraRolls(session, extras, isCritical),
		]});
}
function extraRolls (session, ids, isCritical) {
	const {character, sheet} = session;
	return ids.map(id => sheet.features.find(it => it.id === id)).filter(it => canUse(character, sheet, it)).map(it => [`+ ${it.dice.dice} ${it.name}`, () => {
		if (it.spends || it.uses) session.change(to => applyFeature(to, session.sheet, it));
		rollAmount(session, it.name, it.dice.dice, {type: it.dice.type, isCritical, actions: extraRolls(session, ids.filter(other => other !== it.id), isCritical)});
	}]);
}

/* ----- Features ----- */

const HEALING = {
	healing: ["Heal yourself", (character, session, total) => heal(character, session.sheet, total)],
	temporary: ["Take them", (character, session, total) => gainTemporary(character, total)],
};
/** Use a feature: it is turned on or off, what it costs is spent, and its dice are rolled. `fn(character)` is what else it does. */
export function useFeature (session, feature, fn = null) {
	const {id, name, activation, dice, spends} = feature;
	const isOn = session.character.state.on.includes(id);
	const [label, take] = HEALING[dice?.is] ?? [];
	const isFixed = !!take && !/d/.test(dice.dice);
	use(session, {unit: activation, name, note: isOn ? "ends" : spends ? describeCost(spends) : ""}, it => {
		applyFeature(it, session.sheet, feature);
		fn?.(it);
		if (isFixed) take(it, session, Number(dice.dice));
	});
	if (isFixed) toast(`${name}: ${describeDice(feature)}.`, ["Undo", () => session.undo()]);
	else if (dice && !isOn && !isRollOff(session)) rollAmount(session, name, dice.dice, {type: dice.type, actions: take ? [[label, total => session.change(it => take(it, session, total))]] : []});
}

/** "2 focus points", or "1 to 9 sorcery points" */
export const describeCost = ({name, amount, most}) => `${amount}${most ? ` to ${most}` : ""} ${name.toLowerCase()}${(most ?? amount) === 1 ? "" : "s"}`.replace(/dies$/, "dice");
const AMOUNTS = {healing: it => `${it} hit points back`, temporary: it => `${it} temporary hit points`, reduction: it => `${it} less damage`, extra: it => `+${it}`};
/** What the dice of a feature are for: "1d10 + 5 hit points back" */
export const describeDice = ({dice}) => dice ? [AMOUNTS[dice.is]?.(dice.dice) ?? dice.dice, dice.type ?? (dice.is === "extra" && "damage")].filter(Boolean).join(" ") : "";

/** A number of feet and the like with a bar: how much is gone of the whole. */
export function drawBar (share, className = "") {
	const bar = h("div", {class: `load-bar ${className}`}, h("span"));
	bar.style.setProperty("--share", Math.max(0, Math.min(1, share || 0)));
	return bar;
}
