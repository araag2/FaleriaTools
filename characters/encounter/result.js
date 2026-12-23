import {applyRoll, damageOf, newTarget, outcomeOf, readHit, readTyped, rollFor} from "../model/encounter/outcome.js";
import {DAMAGE, HEAL, pAskAmount} from "../hit-points.js";
import {colored, symbol} from "../../tools/shared/symbols.js";
import {glyph, segments, signed} from "../view.js";
import {h, iconButton} from "../../tools/shared/dom.js";
import {ABILITY_NAMES} from "../model/rules.js";
import {tokenOf} from "./token.js";

/**
 * Rolls, and who they are for. A roll waits in the strip at the bottom until the DM clicks its targets, and is done to them at once.
 * It can be changed there afterwards, such as to half the damage: that takes back what it did and does it again, all as one change.
 *
 * `ui.roll` is {roll, targets, isPicking, mark}, with the roll and targets as in model/encounter/outcome.js.
 * While `isPicking`, a click on a fighter is for the roll. `mark` is the change that did it, once there is one: after another change, the roll is history.
 */

const currentRoll = ({ui, mark}) => ui.roll && (!ui.roll.mark || ui.roll.mark === mark) ? ui.roll : null;
export const isPicking = session => !!currentRoll(session)?.isPicking;
export const targetOf = (session, id) => currentRoll(session)?.targets.find(it => it.id === id) ?? null;
/** An attack is for one. Anything else can be for several. */
const isForMany = ({hit}) => !hit;

export function closeRoll (session) {
	session.ui.roll = null;
	session.show();
}
/** The targets are all there. */
export function endPicking (session) {
	const at = currentRoll(session);
	if (!at.targets.length) return closeRoll(session);
	at.isPicking = false;
	session.show();
}

/** Do the roll to its targets, instead of what it did before. */
function apply (session, more) {
	const at = Object.assign(session.ui.roll, more);
	const fn = encounter => applyRoll(encounter, session.table, at.roll, at.targets);
	if (at.mark) return session.changeAgain(fn);
	session.change(fn);
	at.mark = session.mark;
}
const changeRoll = (session, more) => {
	const {roll, targets} = session.ui.roll;
	if (targets.length) return apply(session, {roll: {...roll, ...more}});
	Object.assign(roll, more);
	session.show();
};
const changeTarget = (session, id, more) => apply(session, {targets: session.ui.roll.targets.map(it => it.id === id ? {...it, ...more} : it)});

/** Something that a fighter can do: `mode` is with advantage or disadvantage. */
export function rollPart (session, fighter, part, mode) {
	Object.assign(session.ui, {roll: {roll: rollFor(part, {by: fighter.id, mode}), targets: [], isPicking: true, mark: null}, mode: null, isOpen: false});
	session.show();
}

/** Click one while picking. */
export function pickTarget (session, id) {
	const {roll, targets} = currentRoll(session);
	if (!isForMany(roll)) return apply(session, {targets: [newTarget(id)], isPicking: false});
	apply(session, {targets: targets.some(it => it.id === id) ? targets.filter(it => it.id !== id) : [...targets, newTarget(id)]});
}

/** Type damage or healing for some of them. */
export async function pTypeAmount (session, ids) {
	const names = ids.map(id => session.fighter(id).name);
	const [kind, typed] = await pAskAmount(names.length > 3 ? `${names.length} creatures` : names.join(", "), [DAMAGE, HEAL, ["temp", [glyph("shield"), "Temporary"]]], {read: readTyped, problem: "Enter a number, or dice such as 3d6. The type of damage can follow, such as 14 fire.", placeholder: "14, 3d6 or 14 fire", inputMode: "text"}) ?? [];
	if (!kind) return;
	const name = {damage: "Damage", heal: "Healing", temp: "Temporary hit points"}[kind];
	session.ui.roll = {roll: rollFor({name, damage: [typed]}, {kind}), targets: ids.map(id => newTarget(id)), isPicking: false, mark: null};
	session.ui.picked.clear();
	apply(session);
}

/* ----- What it says ----- */

const VERDICTS = {hit: ["Hit", "is-hit"], critical: ["Critical hit", "is-hit"], miss: ["Miss", "is-miss"], saved: ["Saved", "is-miss"], failed: ["Failed", "is-hit"]};
const SIGNS = {damage: "−", heal: "+", temp: "+"};

/** For the list: whether an attack would hit, or what a target got, as [text, class]. Null if there is nothing to say. */
export function verdictOf (session, fighter) {
	const {roll, isPicking: isOn} = currentRoll(session) ?? {};
	if (!roll) return null;
	const target = targetOf(session, fighter.id);
	if (!target) return isOn && roll.hit && fighter.id !== roll.by ? VERDICTS[outcomeOf(roll, fighter, newTarget(fighter.id)).verdict] : null;
	const {verdict, amount} = outcomeOf(roll, fighter, target);
	if (amount) return [`${SIGNS[roll.kind]}${amount}`, roll.kind === "damage" ? "is-hit is-amount" : "is-heal is-amount"];
	if (!roll.hit && !roll.save) return ["No effect", "is-miss"];
	return VERDICTS[verdict] ?? ["Save?", "is-open"];
}

const drawDie = (die, isDropped) => h("span", {class: `die ${isDropped ? "is-dropped" : ""}`, title: `d${die.faces}`}, Math.abs(die.value));

function drawHit (session, roll) {
	const {dice, kept, total, isCritical, isFumble} = readHit(roll);
	const {mode, bonus} = roll.hit;
	return h("div", {class: `result-part ${isCritical ? "is-best" : isFumble ? "is-worst" : ""}`},
		h("b", {class: "result-total"}, total),
		h("div", {},
			h("span", {class: "result-line"}, h("strong", {}, isCritical ? "Critical hit" : "to hit"), dice.map(it => drawDie(it, it !== kept)), h("span", {class: "hint"}, signed(bonus))),
			segments([["Disadvantage", "Disadv."], [null, "Normal"], ["Advantage", "Adv."]], mode, to => changeRoll(session, {hit: {...roll.hit, mode: to}}), {key: "result/mode"}),
		),
	);
}

function drawDamage (session, roll) {
	const isCritical = !!roll.hit && readHit(roll).isCritical;
	const parts = damageOf(roll, isCritical);
	const total = parts.reduce((all, it) => all + it.amount, 0);
	const drawType = ({type, amount, rolls, plus}, i) => {
		const el = h("span", {class: "result-type", title: [rolls.map(it => it.value).join(" + "), plus && signed(plus)].filter(Boolean).join(" ")}, symbol("damage", type), parts.length > 1 && h("b", {}, amount), type ?? "", rolls.length > 0 && h("small", {}, roll.damage[i].dice));
		return type ? colored(el, "damage", type) : el;
	};
	return h("div", {class: "result-part"},
		h("b", {class: "result-total"}, total),
		h("div", {},
			h("span", {class: "result-line"}, roll.kind === "damage" ? h("strong", {}, "damage") : null, parts.map(drawType)),
			!!roll.hit && h("label", {class: "check"}, h("input", {"type": "checkbox", "checked": isCritical, "data-key": "result/critical", "onchange": evt => changeRoll(session, {isCritical: evt.target.checked})}), "Critical"),
		),
	);
}

const shareLabel = (label, title) => h("span", {title}, label);
const DEFENSES = {0: "immune to", 2: "vulnerable to"};
const SHARES = [[0, "0", "No damage"], [0.5, "½", "Half the damage"], [1, "Full", "All of the damage"], [2, "×2", "Double the damage"]];
function drawTarget (session, roll, target) {
	const fighter = session.fighter(target.id);
	const {verdict, save, amount, factors, notes} = outcomeOf(roll, fighter, target);
	const total = damageOf(roll, verdict === "critical").reduce((all, it) => all + it.amount, 0);
	const current = target.share ?? (amount == null ? null : [1, 0.5, 0, 2].find(it => Math.floor(total * it) === amount));
	return h("li", {class: "result-target"},
		tokenOf(fighter, "result"),
		h("div", {class: "result-who"},
			h("strong", {}, fighter.name),
			h("span", {class: "hint"}, [
				!!verdict && (roll.hit || roll.save) && (save == null ? VERDICTS[verdict][0] : `${VERDICTS[verdict][0]} with ${save}`),
				!!roll.hit && `AC ${fighter.ac}`,
				amount != null && total > 0 && roll.kind === "damage" && `takes ${amount}`,
				...factors.map((it, i) => it === 1 || target.share != null ? null : `${DEFENSES[it] ?? "resists"} ${roll.damage[i].type}`),
				...notes,
			].filter(Boolean).join(" · ")),
		),
		!!roll.save && !roll.hit && segments([["saved", "Saved"], ["failed", "Failed"]], verdict, to => changeTarget(session, target.id, {verdict: to, share: null}), {key: `result/${target.id}/save`}),
		total > 0 && roll.kind === "damage" && (amount != null || !!target.share) && segments(SHARES.map(([id, label, title]) => [id, shareLabel(label, title)]), current, to => changeTarget(session, target.id, {share: to}), {key: `result/${target.id}/share`}),
	);
}

/** The strip at the bottom, or null without a roll. */
export function drawResult (session) {
	const at = currentRoll(session);
	if (!at) return null;
	const {roll, targets, isPicking: isOn} = at;
	const isMany = isForMany(roll);
	const by = session.fighter(roll.by);
	return [
		h("div", {class: "result-name"}, h("strong", {}, roll.name), by && h("span", {class: "hint"}, by.name)),
		!!roll.hit && drawHit(session, roll),
		!!roll.damage.length && drawDamage(session, roll),
		!!roll.save && h("div", {class: "result-save"}, h("strong", {}, `${ABILITY_NAMES[roll.save.ability]} save, DC ${roll.save.dc}`), h("span", {class: "hint"}, roll.hit ? "If it hits: read the text" : roll.save.isHalf ? "Half damage if saved" : "")),
		h("div", {class: "result-for"},
			!!targets.length && h("ul", {}, targets.map(it => drawTarget(session, roll, it))),
			isOn && h("p", {class: "result-ask"}, glyph("bullseye"), targets.length ? "Click others, or again to leave one out" : isMany ? "Click everyone it is for" : "Click the target"),
			h("div", {class: "result-more"},
				isOn && !!targets.length && h("button", {"type": "button", "class": "button main", "data-key": "result/done", "onclick": () => endPicking(session)}, "Done"),
				!isOn && h("button", {"type": "button", "class": "text-button", "data-key": "result/more", "onclick": () => { at.isPicking = true; session.show(); }}, isMany ? "More targets" : "Other target"),
			),
		),
		iconButton("close", "Close (Esc)", () => closeRoll(session), {"data-key": "result/close"}),
	];
}
