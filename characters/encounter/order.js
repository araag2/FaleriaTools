import {askEffect, checksOf, chipsOf, drawChecks, drawChips, effectButton} from "./effects.js";
import {bringThem, menuOf, menuOfPicked, pAskInitiative} from "./change.js";
import {difficultyButton} from "./difficulty.js";
import {drawDeath} from "./death.js";
import {isPicking, openRoll, pickTarget, targetOf, verdictOf} from "./result.js";
import {colored, symbol} from "../../tools/shared/symbols.js";
import {fill, glyph, makeRows} from "../view.js";
import {h, icon, iconButton, menuButton} from "../../tools/shared/dom.js";
import {hasReacted, reactionButton} from "./reaction.js";
import {askAmount} from "./amount.js";
import {drawHitPointBar} from "../hit-points.js";
import {makeDraggable} from "../drag.js";
import {marksOf} from "./numbers.js";
import {moveBefore} from "../model/encounter/turns.js";
import {sharing} from "./sharing.js";
import {tokenOf} from "./token.js";

/** The list of everyone in the fight, in the order of their turns, and below it those who are in reserve. */

/** One that is clicked while the DM chooses targets is one. With Ctrl or Shift, or after "Select several", more can be picked for the same damage. */
function click (session, id, evt) {
	const {picked, isPickingMore} = session.ui;
	if (isPicking(session)) return pickTarget(session, id);
	if (!isPickingMore && !evt.ctrlKey && !evt.metaKey && !evt.shiftKey) { picked.clear(); return session.open(id); }
	picked[picked.has(id) ? "delete" : "add"](id);
	session.show();
}

function drop (session, id, to) {
	const {turns} = session.table;
	const [, where, other] = /^(\w+)\/(.+)$/.exec(to);
	const at = turns.findIndex(it => it.id === other) + (where === "after" ? 1 : 0);
	const from = turns.findIndex(it => it.id === id);
	if (at !== from && at !== from + 1) session.change(it => moveBefore(it, session.table, id, turns.slice(at).find(one => !one.isLair)?.id ?? null));
}

const drawHalves = id => ["before", "after"].map(half => h("span", {"class": `drop-half is-${half}`, "data-drop": `${half}/${id}`}));

/** The turn of a lair: a click shows what it can do. */
const drawLair = (session, {id, name, initiative, side, isCurrent, isDown}) => h("li", {"class": `fighter is-lair is-${side} ${isCurrent ? "is-current" : ""} ${isDown ? "is-down" : ""}`, "ariaCurrent": isCurrent ? "true" : null},
	h("span", {class: "fighter-turn"}, initiative),
	h("button", {"type": "button", "class": "fighter-main", "title": "Show its lair actions", "data-key": `${id}/main`, "onclick": () => session.open(id)}, colored(h("span", {class: "lair-mark"}, symbol("use", "lair")), "use", "lair"), h("span", {class: "fighter-name"}, name)),
	drawHalves(id),
);

/** What players know of it, if that isn't what the DM sees: "" if they don't see it at all. `names` are theirs, or null while nothing is shared. */
const aliasOf = ({id, name, hero, isHidden, isReserve}, names) => isHidden ? "" : !names || hero || isReserve || names.get(id) === name ? null : names.get(id);

/** All that a row shows. */
function lookAt (session, it, {isOn, shown, names}) {
	if (it.isLair) return {id: it.id, isLair: true, name: it.name, initiative: it.initiative, side: it.side, isDown: it.isDown, isCurrent: session.table.current?.id === it.id};
	const {id, name, picture, type, side, initiative, ac, hp, left, temp, isDown, isReserve, isMinion, hero, isStable, isDead} = it;
	return {id, name, picture, type, side, initiative, ac, hp, left, temp, isDown, isReserve, isMinion, isOver: isDown && (!hero || isDead), death: hero && isDown ? {isStable, isDead, ...it.death} : null, marks: marksOf(it), isOn, chips: chipsOf(session, id), checks: checksOf(session, id), verdict: verdictOf(session, it), isCurrent: session.table.current?.id === id, isShown: shown?.id === id, isPicked: session.ui.picked.has(id), alias: aliasOf(it, names), isTarget: !!targetOf(session, id), isUsed: hasReacted(it)};
}

function drawRow (session, look) {
	if (look.isLair) return drawLair(session, look);
	const {id, name, side, initiative, ac, hp, left, temp, isDown, isReserve, isMinion, isOver, death, marks, isOn, chips, checks, verdict, isCurrent, isShown, isPicked, alias, isTarget, isUsed} = look;
	const find = () => session.fighter(id);
	const classes = [`is-${side}`, isCurrent && "is-current", isShown && "is-shown", isDown && "is-down", isOver && "is-over", isPicked && "is-picked", isTarget && "is-target", isReserve && "is-reserve"];
	const el = h("li", {"class": `fighter ${classes.filter(Boolean).join(" ")}`, "ariaCurrent": isCurrent ? "true" : null},
		isReserve
			? h("button", {"type": "button", "class": "fighter-turn", "title": "Bring it into the fight", "ariaLabel": `Bring ${name} into the fight`, "data-key": `${id}/bring`, "onclick": () => bringThem(session, [id])}, icon("up"))
			: h("button", {"type": "button", "class": "fighter-turn", "title": "Initiative", "data-key": `${id}/initiative`, "onclick": () => pAskInitiative(session, find())}, initiative ?? "–"),
		h("button", {"type": "button", "class": "fighter-main", "title": isOn ? "Click if the roll is for it" : "", "data-key": `${id}/main`, "onclick": evt => click(session, id, evt)}, tokenOf(look, "list"), h("span", {class: "fighter-name"}, name, alias !== null && h("small", {class: "fighter-alias", title: alias ? `Players see “${alias}”` : "Players don't see it"}, glyph(alias ? "eye" : "eye-slash"), alias || "Hidden"))),
		effectButton(session, id, glyph("tag"), {class: "icon-button fighter-add"}),
		!!verdict && (isOn ? h("span", {class: `verdict ${verdict[1]}`}, verdict[0]) : h("button", {"type": "button", "class": `verdict ${verdict[1]}`, "title": "Change it", "data-key": `${id}/verdict`, "onclick": () => openRoll(session)}, verdict[0])),
		!isReserve && reactionButton(session, {isUsed, find, key: id}),
		h("span", {class: "fighter-ac", title: "Armor class"}, glyph("shield-halved"), ac),
		h("button", {"type": "button", "class": "fighter-hp", "title": "Damage and healing", "data-key": `${id}/hp`, "onclick": evt => askAmount(session, isPicked ? [...session.ui.picked] : [id], evt.currentTarget)},
			isMinion
				? h("span", {title: "Any damage takes it down"}, isDown ? "Down" : "Minion")
				: [h("span", {}, h("b", {}, left), ` / ${hp}`, !!temp && h("em", {title: "Temporary hit points"}, `+${temp}`)), drawHitPointBar(left, hp, marks)],
		),
		menuButton(icon("more"), () => menuOf(session, find()), {"class": "icon-button", "title": "More", "ariaLabel": `More for ${name}`, "data-key": `${id}/more`}),
		(chips.length > 0 || checks.length > 0 || !!death) && h("div", {class: "effects"}, !!death && drawDeath(session, {id, ...death, death}), drawChips(session, id, chips), drawChecks(session, find(), checks)),
		drawHalves(id),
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
		menuButton("More", () => menuOfPicked(session), {class: "button"}),
		iconButton("close", "Select nobody", () => { session.ui.picked.clear(); session.show(); }),
	);
	const list = h("ol", {class: "order"});
	const drawRows = makeRows(list, it => drawRow(session, it));
	const waiting = h("ol", {class: "order"});
	const drawWaiting = makeRows(waiting, it => drawRow(session, it));
	const difficulty = h("div", {class: "order-foot"});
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
		const {ui: {picked}, encounter: {combat}, table: {fighters, turns, reserve: others}, shown} = session;
		for (const id of picked) if (!session.fighter(id)) picked.delete(id);
		if (!picked.size) session.ui.isPickingMore = false;
		bar.hidden = !picked.size;
		bar.firstChild.textContent = `${picked.size} selected`;
		const isOn = isPicking(session);
		const names = sharing.namesFor(session);
		list.classList.toggle("is-picking", isOn);
		drawRows((combat ? turns : fighters).map(it => lookAt(session, it, {isOn, shown, names})));
		fill(difficulty, difficultyButton(session));
		reserve.hidden = !others.length;
		count.textContent = others.length;
		drawWaiting(others.map(it => lookAt(session, it, {isOn: false, shown, names})));
	};
	return {el: h("section", {"class": "order-pane", "data-scroll": "order"}, bar, list, difficulty, reserve), draw};
}
