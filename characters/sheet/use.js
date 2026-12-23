import {act, startCombat} from "../model/round.js";
import {h} from "../../tools/shared/dom.js";
import {rollAmount, rollTotal} from "../rolls.js";
import {toggleOn} from "../model/play.js";

/** Doing something in play: it changes the character, and in combat it uses the action and goes to the log. */

/** On the Round tab, doing something starts the combat. */
export const isInCombat = ({character}) => !!character.state.combat || character.view.tab === "round";

/** `unit` is what it takes, such as "bonus", and `fn(character)` what else changes. */
export function use (session, {unit, name, note}, fn = null) {
	if (!fn && !isInCombat(session)) return;
	session.change(it => {
		if (isInCombat(session) && !it.state.combat) startCombat(it);
		act(it, {unit, name, note});
		fn?.(it);
	});
}

/** Roll to hit; the damage can follow. */
export function attack (session, id, {unit = null} = {}) {
	const find = () => session.sheet.attacks.find(it => it.id === id);
	const {name, unit: usual, hit} = find();
	use(session, {unit: unit ?? usual, name});
	if (!session.character.view.isRollOff) rollTotal(session, name, hit, {next: damageOf(session, name, find)});
}
/** What follows a hit: the damage as {label, fn}. `find()` gives {dice, damageType}. */
export const damageOf = (session, name, find) => ({label: "Damage", fn: isCritical => rollAmount(session, name, find().dice, {type: find().damageType, isCritical})});

/** Use a feature: it is turned on or off, or one of its uses is spent. */
export function useFeature (session, feature) {
	const {id, name, activation, isSwitch} = feature;
	const uses = session.sheet.resources.find(it => it.id === id);
	const isOn = session.character.state.on.includes(id);
	use(session, {unit: activation, name, note: isOn ? "ends" : ""}, it => {
		if (isSwitch) toggleOn(it, id);
		if (uses && !isOn) it.state.uses[id] = Math.min(uses.max, (it.state.uses[id] ?? 0) + 1);
	});
}

/** A number of feet and the like with a bar: how much is gone of the whole. */
export function drawBar (share, className = "") {
	const bar = h("div", {class: `load-bar ${className}`}, h("span"));
	bar.style.setProperty("--share", Math.max(0, Math.min(1, share || 0)));
	return bar;
}
