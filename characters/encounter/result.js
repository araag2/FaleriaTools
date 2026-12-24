import {applyRoll, damageOf, newTarget, outcomeOf, readHit, rollFor} from "../model/encounter/outcome.js";
import {colored, symbol} from "../../tools/shared/symbols.js";
import {drawDice, hitDice} from "./dice.js";
import {glyph, segments, signed} from "../view.js";
import {h, iconButton, toast} from "../../tools/shared/dom.js";
import {ABILITY_NAMES} from "../model/rules.js";
import {logRoll} from "../model/encounter/log.js";
import {readDice, shortDice} from "../model/dice.js";
import {offerEnd} from "./end.js";
import {tokenOf} from "./token.js";

/**
 * Rolls, and who they are for. The last one is in the strip at the bottom. If the DM wants, a click on "Choose target" and on a fighter does it to them.
 * It can be changed there afterwards, such as to half the damage: that takes back what it did and does it again, all as one change. Each is in the log.
 *
 * `ui.roll` is {roll, targets, isPicking, isQuiet, spend, mark}, with the roll and targets as in model/encounter/outcome.js.
 * While `isPicking`, a click on a fighter is for the roll. One that `isQuiet` isn't in the strip, only next to its targets.
 * `spend(encounter)` is what else it does, such as using up a spell slot, or null.
 * `mark` is the change that did it, once there is one: after another change, the roll is history.
 */

const currentRoll = ({ui, mark}) => ui.roll && (!ui.roll.mark || ui.roll.mark === mark) ? ui.roll : null;
export const isPicking = session => !!currentRoll(session)?.isPicking;
export const targetOf = (session, id) => currentRoll(session)?.targets.find(it => it.id === id) ?? null;
/** An attack is for one. Anything else can be for several. */
const isForMany = ({hit}) => !hit;
const canHaveTargets = ({kind}) => kind !== "check";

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

/** Let the next clicks on fighters choose who the roll is for, or stop that. */
export function togglePicking (session) {
	const at = currentRoll(session);
	if (!at || !canHaveTargets(at.roll)) return;
	if (at.isPicking) return endPicking(session);
	Object.assign(at, {isPicking: true, isQuiet: false});
	session.ui.isOpen = false; // a phone shows the list for it
	session.show();
}

const start = (roll, more = {}) => ({roll, targets: [], isPicking: false, isQuiet: false, spend: null, mark: null, ...more});
/** Show a roll in the strip, and write it in the log. Only one that spends something is a change that undo takes back. */
function showRoll (session, roll, spend = null) {
	Object.assign(session.ui, {roll: start({...roll, ...spend && {isUse: true}}, {spend}), mode: null});
	if (spend) apply(session);
	else session.amend(it => logRoll(it, session.table, roll));
}
/** Choose who one of the log is for. If it was already for someone, it is written once more. */
export function showOldRoll (session, {roll, results}) {
	session.ui.roll = start({...structuredClone(roll), ...results.length && {id: crypto.randomUUID(), isUse: false}});
	togglePicking(session);
}

/** Do the roll to its targets, instead of what it did before. */
function apply (session, more) {
	const at = Object.assign(session.ui.roll, more);
	let results;
	const fn = encounter => {
		at.spend?.(encounter);
		logRoll(encounter, session.table, at.roll); // first, as what comes of it is written after it
		results = applyRoll(encounter, session.table, at.roll, at.targets);
		logRoll(encounter, session.table, at.roll, results);
	};
	if (at.mark) session.changeAgain(fn);
	else {
		session.change(fn);
		at.mark = session.mark;
	}
	const {combat} = session.encounter;
	if (results.some(it => it.phases)) tellPhases(session, results);
	else if (combat && results.some(it => it.isDown) && !session.table.fighters.some(it => it.side === "foe" && !it.isDown)) offerEnd(session);
}
/** The DM has something to say then. */
function tellPhases (session, results) {
	const reached = results.filter(it => it.phases);
	toast(reached.map(({name, phases}) => `${name}: ${phases.map(it => [it.name, it.hp && `It has ${it.hp} hit points now.`, it.note].filter(Boolean).join(". ").replace("..", ".")).join(" ")}`).join(" "), ["Show", () => session.open(reached[0].id)]);
}
const changeRoll = (session, more) => {
	const {roll, targets} = session.ui.roll;
	const changed = {...roll, ...more};
	if (targets.length) return apply(session, {roll: changed});
	session.ui.roll.roll = changed;
	session.amend(it => logRoll(it, session.table, changed));
};
const changeTarget = (session, id, more) => apply(session, {targets: session.ui.roll.targets.map(it => it.id === id ? {...it, ...more} : it)});

/** Something that a fighter can do: `mode` is with advantage or disadvantage, and `spend(encounter)` what it uses up. */
export const rollPart = (session, fighter, part, mode, spend) => showRoll(session, rollFor(part, {by: fighter.id, mode}), spend);
/** An ability check, a skill or a saving throw. */
export const rollCheck = (session, fighter, name, bonus, mode) => rollPart(session, fighter, {name, hit: bonus, kind: "check"}, mode);

const shortName = name => name?.split(" (")[0];
/** What the DM reads: its bite, for dice in that text. A stat block in the style of the books only has the names. */
function partOf (fighter, el) {
	const id = el.closest("[data-part]")?.dataset.part;
	const name = shortName(el.closest("[data-roll-name-ancestor]")?.dataset.rollNameAncestor);
	return fighter?.parts.find(it => id ? it.id === id : shortName(it.name) === name);
}
/** Dice in the text of a fighter: as `textroll` in rolls.js gives them. */
export function rollText (session, {name = null, dice, type, isD20, isHealing}, el) {
	const fighter = session.fighter(el.closest("[data-fighter]")?.dataset.fighter);
	const part = partOf(fighter, el);
	// An attack rolls with its damage
	if (isD20 && part?.hit != null) return rollPart(session, fighter, part, session.ui.mode);
	const more = isD20 ? {hit: readDice(dice).plus, kind: "check"} : {damage: [{dice: shortDice(dice), type}], kind: isHealing ? "heal" : "damage"};
	showRoll(session, rollFor({id: part?.id, name: part?.name ?? name ?? dice, ...more}, {by: fighter?.id, mode: session.ui.mode}));
}

/** Click one while picking. */
export function pickTarget (session, id) {
	const {roll, targets} = currentRoll(session);
	if (!isForMany(roll)) return apply(session, {targets: [newTarget(id)], isPicking: false});
	apply(session, {targets: targets.some(it => it.id === id) ? targets.filter(it => it.id !== id) : [...targets, newTarget(id)]});
}

const KINDS = {damage: "Damage", heal: "Healing", temp: "Temporary hit points"};
/** Damage or healing that the DM typed as {dice, type}, for some of them. */
export function rollTyped (session, ids, kind, typed) {
	session.ui.roll = start(rollFor({name: KINDS[kind], damage: [typed], kind}), {targets: ids.map(id => newTarget(id)), isQuiet: true});
	session.ui.picked.clear();
	apply(session);
}
/** Show it in the strip after all, such as to halve it. */
export function openRoll (session) {
	session.ui.roll.isQuiet = false;
	session.show();
}

/* ----- What it says ----- */

export const VERDICTS = {hit: ["Hit", "is-hit"], critical: ["Critical hit", "is-hit"], miss: ["Miss", "is-miss"], saved: ["Saved", "is-miss"], failed: ["Failed", "is-hit"]};
export const SIGNS = {damage: "−", heal: "+", temp: "+"};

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

function drawHit (session, roll) {
	const {kept, total, isCritical, isFumble} = readHit(roll);
	const {mode} = roll.hit;
	return h("div", {class: `result-part ${isCritical ? "is-best" : isFumble ? "is-worst" : ""}`},
		h("b", {class: "result-total"}, total),
		h("div", {},
			h("span", {class: "result-line"}, h("strong", {}, roll.kind === "check" ? `on ${kept.value}` : isCritical ? "Critical hit" : "to hit"), drawDice(hitDice(roll))),
			segments([["Disadvantage", "Disadv."], [null, "Normal"], ["Advantage", "Adv."]], mode, to => changeRoll(session, {hit: {...roll.hit, mode: to}}), {key: "result/mode"}),
		),
	);
}

/** With more dice than that, the strip only has their formula. */
const FEW_DICE = 8;

function drawDamage (session, roll) {
	const isCritical = !!roll.hit && readHit(roll).isCritical;
	const parts = damageOf(roll, isCritical);
	const total = parts.reduce((all, it) => all + it.amount, 0);
	const drawType = ({type, amount, rolls, plus}, i) => {
		const el = h("span", {class: "result-type", title: [rolls.map(it => it.value).join(" + "), plus && signed(plus)].filter(Boolean).join(" ")}, symbol("damage", type), parts.length > 1 && h("b", {}, amount), type ?? "", rolls.length > FEW_DICE && h("small", {}, roll.damage[i].dice));
		return [type ? colored(el, "damage", type) : el, rolls.length <= FEW_DICE && h("span", {class: "result-dice"}, drawDice({rolls, plus}))];
	};
	return h("div", {class: "result-part"},
		h("b", {class: "result-total"}, total),
		h("div", {},
			h("span", {class: "result-line"}, h("strong", {}, {damage: "damage", heal: "healing"}[roll.kind] ?? "temporary"), parts.map(drawType)),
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
	if (!at || at.isQuiet) return null;
	const {roll, targets, isPicking: isOn} = at;
	const isMany = isForMany(roll);
	const choose = targets.length ? isMany ? "More targets" : "Other target" : isMany ? "Choose targets" : "Choose target";
	const by = session.fighter(roll.by);
	return [
		h("div", {class: "result-name"}, h("strong", {}, roll.name), h("span", {class: "hint"}, by?.name)),
		!!roll.hit && drawHit(session, roll),
		!!roll.damage.length && drawDamage(session, roll),
		!!roll.save && h("div", {class: "result-save"}, h("strong", {}, `${ABILITY_NAMES[roll.save.ability]} save, DC ${roll.save.dc}`), h("span", {class: "hint"}, roll.hit ? "If it hits: read the text" : roll.save.isHalf ? "Half damage if saved" : "")),
		h("div", {class: "result-for"},
			!!targets.length && h("ul", {}, targets.map(it => drawTarget(session, roll, it))),
			isOn && h("p", {class: "result-ask"}, glyph("bullseye"), targets.length ? "Choose others, or one again to leave it out" : isMany ? "Choose everyone it is for" : "Choose the target"),
			canHaveTargets(roll) && (!isOn || targets.length > 0) && h("div", {class: "result-more"},
				h("button", {"type": "button", "class": targets.length && !isOn ? "text-button" : "button main", "data-key": "result/pick", "title": "Key T", "onclick": () => togglePicking(session)}, isOn ? "Done" : [glyph("bullseye"), choose]),
			),
		),
		iconButton("close", "Close (Esc)", () => closeRoll(session), {"data-key": "result/close"}),
	];
}
