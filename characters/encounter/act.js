import {allCosts, canPay, costOf, setUsed, spend} from "../model/encounter/uses.js";
import {h, iconButton} from "../../tools/shared/dom.js";
import {drawNumbers} from "../creature.js";
import {drawPips} from "../uses.js";
import {layout} from "./layout.js";
import {logEvent} from "../model/encounter/log.js";
import {modeOf} from "./dice.js";
import {rollPart} from "./result.js";
import {signOf} from "./signs.js";
import {toText} from "../texts.js";

/** Something that a fighter can do, as a line: a click on the name rolls it, points show how often it can still be used, and the arrow opens its text. */

export const canRoll = part => part.hit != null || !!part.damage?.length || !!part.save;

/** Points to tick off. With `isLogged`, using one that way is written down. */
export function drawCost (session, {id, used}, {key, max}, name, {isLogged = false} = {}) {
	const count = used[key] ?? 0;
	return drawPips(max, count, to => session.change(it => {
		setUsed(it, id, key, to);
		if (isLogged && to > count) logEvent(it, session.table, `uses ${name}`, {by: id});
	}), name);
}

/**
 * `name` and `note` are what it says, `sign` an icon in front, and `marks` anything to show next to them. `act(evt)` is what a click does. Without it, that opens the text, as `drawText` gives it.
 * `points` are how often it can still be used, and `tools` what else there is at the end. `isTextOpen` is for something that only has its text.
 * `key` is what everything has in common that shares whether the text is open.
 */
export function drawAct (session, {key, id, name, note = "", sign = null, marks = null, act = null, points = null, isSpent = false, tools = null, drawText = null, isTextOpen = false}) {
	const {openParts} = session.ui;
	const isOpen = !!drawText && (isTextOpen || layout.style === "full") !== openParts.has(key);
	const toggle = () => {
		openParts[openParts.has(key) ? "delete" : "add"](key);
		session.show();
	};
	return h("div", {"class": `feature act ${act ? "can-roll" : ""} ${isSpent ? "is-spent" : ""}`, "data-part": id},
		h("div", {class: "line"},
			h("button", {"type": "button", "class": "act-main", "title": act ? `Roll ${name}` : null, "data-key": `act/${id}`, "onclick": act ?? (drawText ? toggle : null)}, sign, h("span", {class: "line-name"}, name, !!note && h("small", {}, note)), marks),
			points,
			tools,
			!!drawText && iconButton("open", isOpen ? "Close the text" : "Read the text", toggle, {"class": "icon-button act-open", "ariaExpanded": `${isOpen}`, "data-key": `text/${id}`}),
		),
		isOpen && h("div", {class: "feature-text"}, drawText()),
	);
}

/** One of its `parts`. */
export function drawPart (session, fighter, part) {
	// "Fire Breath (Recharge 5–6)"
	const [, name, note] = /^(.+?) \((.+)\)$/.exec(part.name) ?? [null, part.name];
	const cost = costOf(fighter, part);
	const costs = allCosts(cost, part.unit);
	const pay = costs.length ? it => spend(it, fighter.id, costs) : null;
	const isRolled = canRoll(part);
	const isShared = !!cost && !part.uses; // legendary actions have their points above all of them
	return drawAct(session, {
		// All of a kind share what is open. An action without numbers, such as Multiattack, says all in its text
		key: `${fighter.base}/${part.id}`,
		id: part.id,
		name,
		note,
		sign: part.unit === "passive" ? null : signOf(part, name),
		marks: isRolled && drawNumbers(fighter, part),
		act: isRolled ? evt => rollPart(session, fighter, {...part, name}, modeOf(session, evt), pay) : null,
		points: cost && !isShared && drawCost(session, fighter, cost, name, {isLogged: !isRolled}),
		isSpent: !canPay(fighter, costs),
		tools: (isShared || part.unit === "reaction") && !isRolled && h("button", {"type": "button", "class": "text-button", "data-key": `use/${part.id}`, "onclick": () => session.change(it => { pay(it); logEvent(it, session.table, `uses ${name}`, {by: fighter.id}); })}, "Use"),
		drawText: part.entries.length ? () => toText(part.entries) : null,
		isTextOpen: part.unit === "lair" || (!isRolled && part.unit !== "passive"), // the name of a lair action is often only its first words
	});
}
