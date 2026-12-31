import {act} from "../model/round.js";
import {applyFeature, canUse, enterCombat, gainTemporary, heal, isRenewing} from "../model/play.js";
import {h} from "../../tools/shared/dom.js";
import {rollAmount, rollTotal} from "../rolls.js";

/** Doing something in play: it changes the character, and in combat it uses the action and goes to the log. */

/** On the Combat tab, doing something starts the combat. */
export const isInCombat = ({character}) => !!character.state.combat || character.view.tab === "round";

/** `unit` is what it takes, such as "bonus", and `fn(character)` what else changes. */
export function use (session, {unit, name, note}, fn = null) {
	if (!fn && !isInCombat(session)) return;
	session.change(it => {
		if (isInCombat(session)) enterCombat(it, session.sheet);
		act(it, {unit, name, note});
		fn?.(it);
	});
}

/* ----- Attacks ----- */

/** Roll to hit; the damage can follow. */
export function attack (session, id, {unit = null} = {}) {
	const {name, unit: usual, hit, critical} = attackOf(session, id);
	use(session, {unit: unit ?? usual, name});
	if (!session.isRollOff) rollTotal(session, name, hit, {bestFrom: critical.from, next: {label: "Damage", fn: isCritical => rollDamage(session, id, {isCritical})}});
}
const attackOf = ({sheet}, id) => sheet.attacks.find(it => it.id === id);

/** The damage of an attack, and what can come on top of it: Sneak Attack and the like. A versatile weapon can also be held with both hands. */
export function rollDamage (session, id, {isCritical = false, isBoth = false} = {}) {
	const {name, dice, twoHanded, damageType, otherTypes, extras, critical} = attackOf(session, id);
	rollAmount(session, name, isBoth ? twoHanded : dice, {type: damageType,
		otherTypes,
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
/** What can follow a roll of hit points. */
export const healYourself = session => [HEALING.healing[0], total => session.change(it => HEALING.healing[1](it, session, total))];
/** Hit points that need no dice: they count at once. */
export const isFixed = ({dice}) => !!dice && dice.is in HEALING && !/d/.test(dice.dice);
const takeFixed = (character, session, {dice}) => HEALING[dice.is][1](character, session, Number(dice.dice));
const tellFixed = (session, feature) => session.offerUndo(`${feature.name}: ${describeDice(feature)}.`);
/** Only the dice of a feature, without using anything up. */
export function rollFeature (session, feature) {
	const {name, dice} = feature;
	const [label, take] = HEALING[dice.is] ?? [];
	if (isFixed(feature)) {
		session.change(it => takeFixed(it, session, feature));
		tellFixed(session, feature);
	} else rollAmount(session, name, dice.dice, {type: dice.type, actions: take ? [[label, total => session.change(it => take(it, session, total))]] : []});
}
/** Whether its dice are for later, while it is on: when it is turned on, only temporary hit points come at once. */
export const isRolledLater = ({isSwitch, dice}) => !!isSwitch && dice?.is !== "temporary";

/** Use a feature: it is turned on or off, what it costs is spent, and its dice are rolled. `fn(character)` is what else it does. */
export function useFeature (session, feature, fn = null) {
	const {id, name, activation, spends, renews} = feature;
	const isOn = session.character.state.on.includes(id);
	const cost = isRenewing(session.character, session.sheet, feature) ? renews : spends;
	const isNow = !isOn && !!feature.dice && !isRolledLater(feature);
	const isAtOnce = isNow && isFixed(feature);
	use(session, {unit: activation, name, note: isOn ? "ends" : cost ? describeCost(cost) : ""}, it => {
		applyFeature(it, session.sheet, feature);
		fn?.(it);
		if (isAtOnce) takeFixed(it, session, feature);
	});
	if (isAtOnce) tellFixed(session, feature);
	else if (isNow && !session.isRollOff) rollFeature(session, feature);
}

/** "2 focus points", "1 to 9 sorcery points", or "a spell slot of level 2 or higher" */
export const describeCost = ({name, amount, most, slot, isExact}) => slot ? `a spell slot${isExact ? ` of level ${slot}` : slot > 1 ? ` of level ${slot} or higher` : ""}` : `${amount}${most ? ` to ${most}` : ""} ${name.toLowerCase()}${(most ?? amount) === 1 ? "" : "s"}`.replace(/dies$/, "dice").replace(/ kis$/, " ki");
const AMOUNTS = {healing: it => `${it} hit points back`, temporary: it => `${it} temporary hit points`, reduction: it => `${it} less damage`, extra: it => `+${it}`, others: it => `${it} hit points back for others`, shared: it => `${it} hit points to share`};
/** What the dice of a feature are for: "1d10 + 5 hit points back" */
export const describeDice = ({dice}) => dice ? [AMOUNTS[dice.is]?.(dice.dice) ?? dice.dice, dice.type ?? (dice.is === "extra" && "damage")].filter(Boolean).join(" ") : "";

/** A number of feet and the like with a bar: how much is gone of the whole. */
export function drawBar (share, className = "") {
	const bar = h("div", {class: `load-bar ${className}`}, h("span"));
	bar.style.setProperty("--share", Math.max(0, Math.min(1, share || 0)));
	return bar;
}
