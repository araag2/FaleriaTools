import {askEffect, checksOf, chipsOf, drawChecks, drawChips, effectButton} from "./effects.js";
import {bringThem, menuOf, pAskInitiative} from "./change.js";
import {isPicking, openRoll, pickTarget, targetOf, verdictOf} from "./result.js";
import {glyph, makeRows} from "../view.js";
import {h, icon, menuButton} from "../../tools/shared/dom.js";
import {hasReacted, reactionButton} from "./reaction.js";
import {askAmount} from "./amount.js";
import {drawHitPointBar} from "../hit-points.js";
import {makeDraggable} from "../drag.js";
import {moveBefore} from "../model/encounter/turns.js";
import {tokenOf} from "./token.js";

/** The list of everyone in the fight, in the order of their turns, and below it those who are in reserve. */

/** One that is clicked while the DM chooses targets is one. With Ctrl or Shift, several can be picked for the same damage. */
function click (session, id, evt) {
	const {picked} = session.ui;
	if (isPicking(session)) return pickTarget(session, id);
	if (!evt.ctrlKey && !evt.metaKey && !evt.shiftKey) { picked.clear(); return session.open(id); }
	picked[picked.has(id) ? "delete" : "add"](id);
	session.show();
}

function drop (session, id, to) {
	const {fighters} = session.table;
	const [where, other] = to.split("/");
	const at = fighters.findIndex(it => it.id === other) + (where === "after" ? 1 : 0);
	const from = fighters.findIndex(it => it.id === id);
	if (at !== from && at !== from + 1) session.change(it => moveBefore(it, session.table, id, fighters[at]?.id ?? null));
}

/** All that a row shows. */
function lookAt (session, it, {isOn, shown}) {
	const {id, name, picture, type, side, initiative, ac, hp, left, temp, isDown, isReserve} = it;
	return {id, name, picture, type, side, initiative, ac, hp, left, temp, isDown, isReserve, isOn, chips: chipsOf(session, id), checks: checksOf(session, id), verdict: verdictOf(session, it), isCurrent: session.table.current?.id === id, isShown: shown?.id === id, isPicked: session.ui.picked.has(id), isTarget: !!targetOf(session, id), isUsed: hasReacted(it)};
}

function drawRow (session, look) {
	const {id, name, side, initiative, ac, hp, left, temp, isDown, isReserve, isOn, chips, checks, verdict, isCurrent, isShown, isPicked, isTarget, isUsed} = look;
	const find = () => session.fighter(id);
	const classes = [`is-${side}`, isCurrent && "is-current", isShown && "is-shown", isDown && "is-down", isPicked && "is-picked", isTarget && "is-target", isReserve && "is-reserve"];
	const el = h("li", {"class": `fighter ${classes.filter(Boolean).join(" ")}`, "ariaCurrent": isCurrent ? "true" : null},
		isReserve
			? h("button", {"type": "button", "class": "fighter-turn", "title": "Bring it into the fight", "ariaLabel": `Bring ${name} into the fight`, "data-key": `${id}/bring`, "onclick": () => bringThem(session, [id])}, icon("up"))
			: h("button", {"type": "button", "class": "fighter-turn", "title": "Initiative", "data-key": `${id}/initiative`, "onclick": () => pAskInitiative(session, find())}, initiative ?? "–"),
		h("button", {"type": "button", "class": "fighter-main", "title": isOn ? "Click if the roll is for it" : "", "data-key": `${id}/main`, "onclick": evt => click(session, id, evt)}, tokenOf(look, "list"), h("span", {class: "fighter-name"}, name)),
		effectButton(session, id, glyph("tag"), {class: "icon-button fighter-add"}),
		!!verdict && (isOn ? h("span", {class: `verdict ${verdict[1]}`}, verdict[0]) : h("button", {"type": "button", "class": `verdict ${verdict[1]}`, "title": "Change it", "data-key": `${id}/verdict`, "onclick": () => openRoll(session)}, verdict[0])),
		!isReserve && reactionButton(session, {isUsed, find, key: id}),
		h("span", {class: "fighter-ac", title: "Armor class"}, glyph("shield-halved"), ac),
		h("button", {"type": "button", "class": "fighter-hp", "title": "Damage and healing", "data-key": `${id}/hp`, "onclick": evt => askAmount(session, isPicked ? [...session.ui.picked] : [id], evt.currentTarget)},
			h("span", {}, h("b", {}, left), ` / ${hp}`, !!temp && h("em", {title: "Temporary hit points"}, `+${temp}`)),
			drawHitPointBar(left, hp),
		),
		menuButton(icon("more"), () => menuOf(session, find()), {"class": "icon-button", "title": "More", "ariaLabel": `More for ${name}`, "data-key": `${id}/more`}),
		(chips.length > 0 || checks.length > 0) && h("div", {class: "effects"}, drawChips(session, id, chips), drawChecks(session, find(), checks)),
		["before", "after"].map(half => h("span", {"class": `drop-half is-${half}`, "data-drop": `${half}/${id}`})),
	);
	// While choosing targets, all of the row is for that
	if (isOn) {
		el.addEventListener("click", evt => {
			if (evt.target.closest(".fighter-main, [aria-haspopup]")) return;
			evt.stopPropagation();
			pickTarget(session, id);
		}, true);
	}
	return initiative == null || isReserve ? el : makeDraggable(el, {getGhost: () => name, canDrop: to => !to.endsWith(id), drop: to => drop(session, id, to)});
}

/** The list, and `draw` to bring it up to date. */
export function makeOrder (session) {
	const bar = h("div", {class: "picked-bar"},
		h("strong"),
		h("button", {type: "button", class: "button", onclick: evt => askAmount(session, [...session.ui.picked], evt.currentTarget)}, glyph("heart"), "Hit points"),
		h("button", {type: "button", class: "button", onclick: evt => askEffect(session, [...session.ui.picked], evt.currentTarget)}, glyph("tag"), "Effect"),
		h("button", {type: "button", class: "text-button", onclick: () => { session.ui.picked.clear(); session.show(); }}, "Clear"),
	);
	const list = h("ol", {class: "order"});
	const drawRows = makeRows(list, it => drawRow(session, it));
	const waiting = h("ol", {class: "order"});
	const drawWaiting = makeRows(waiting, it => drawRow(session, it));
	const count = h("span", {class: "hint"});
	const reserve = h("section", {class: "reserve"},
		h("header", {},
			h("h3", {}, "In reserve"),
			count,
			h("button", {type: "button", class: "text-button", onclick: () => bringThem(session, session.table.reserve.map(it => it.id))}, icon("up"), "Bring all in"),
		),
		waiting,
	);

	const draw = () => {
		const {ui: {picked}, table: {fighters, reserve: others}, shown} = session;
		for (const id of picked) if (!session.fighter(id)) picked.delete(id);
		bar.hidden = !picked.size;
		bar.firstChild.textContent = `${picked.size} selected`;
		const isOn = isPicking(session);
		list.classList.toggle("is-picking", isOn);
		drawRows(fighters.map(it => lookAt(session, it, {isOn, shown})));
		reserve.hidden = !others.length;
		count.textContent = others.length;
		drawWaiting(others.map(it => lookAt(session, it, {isOn: false, shown})));
	};
	return {el: h("section", {"class": "order-pane", "data-scroll": "order"}, bar, list, reserve), draw};
}
