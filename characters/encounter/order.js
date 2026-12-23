import {isPicking, pTypeAmount, pickTarget, targetOf, verdictOf} from "./result.js";
import {glyph} from "../view.js";
import {h, icon, menuButton} from "../../tools/shared/dom.js";
import {menuOf, pAskInitiative} from "./change.js";
import {drawHitPointBar} from "../hit-points.js";
import {makeDraggable} from "../drag.js";
import {moveBefore} from "../model/encounter/turns.js";
import {tokenOf} from "./token.js";

/** The list of everyone in the fight, in the order of their turns. */

/** One that is clicked while a roll waits is its target. With Ctrl or Shift, several can be picked for the same damage. */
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

/** All that a row shows. A row is only drawn again if that changes. */
function lookAt (session, it, {isOn, shown}) {
	const {id, name, picture, type, side, initiative, ac, hp, left, temp, isDown} = it;
	return {id, name, picture, type, side, initiative, ac, hp, left, temp, isDown, isOn, verdict: verdictOf(session, it), isCurrent: session.table.current?.id === id, isShown: shown?.id === id, isPicked: session.ui.picked.has(id), isTarget: !!targetOf(session, id)};
}

function drawRow (session, look) {
	const {id, name, side, initiative, ac, hp, left, temp, isDown, isOn, verdict, isCurrent, isShown, isPicked, isTarget} = look;
	const find = () => session.fighter(id);
	const classes = [`is-${side}`, isCurrent && "is-current", isShown && "is-shown", isDown && "is-down", isPicked && "is-picked", isTarget && "is-target"];
	const el = h("li", {"class": `fighter ${classes.filter(Boolean).join(" ")}`, "ariaCurrent": isCurrent ? "true" : null},
		h("button", {"type": "button", "class": "fighter-turn", "title": "Initiative", "data-key": `${id}/initiative`, "onclick": () => pAskInitiative(session, find())}, initiative ?? "–"),
		h("button", {"type": "button", "class": "fighter-main", "title": isOn ? "Click if the roll is for it" : "", "data-key": `${id}/main`, "onclick": evt => click(session, id, evt)}, tokenOf(look, "list"), h("span", {class: "fighter-name"}, name)),
		!!verdict && h("span", {class: `verdict ${verdict[1]}`}, verdict[0]),
		h("span", {class: "fighter-ac", title: "Armor class"}, glyph("shield-halved"), ac),
		h("button", {"type": "button", "class": "fighter-hp", "title": "Damage and healing", "data-key": `${id}/hp`, "onclick": () => pTypeAmount(session, isPicked ? [...session.ui.picked] : [id])},
			h("span", {}, h("b", {}, left), ` / ${hp}`, !!temp && h("em", {title: "Temporary hit points"}, `+${temp}`)),
			drawHitPointBar(left, hp),
		),
		menuButton(icon("more"), () => menuOf(session, find()), {"class": "icon-button", "title": "More", "ariaLabel": `More for ${name}`, "data-key": `${id}/more`}),
		["before", "after"].map(half => h("span", {"class": `drop-half is-${half}`, "data-drop": `${half}/${id}`})),
	);
	// While a roll waits, all of the row is for it
	if (isOn) {
		el.addEventListener("click", evt => {
			if (evt.target.closest(".fighter-main, [aria-haspopup]")) return;
			evt.stopPropagation();
			pickTarget(session, id);
		}, true);
	}
	return initiative == null ? el : makeDraggable(el, {getGhost: () => name, canDrop: to => !to.endsWith(id), drop: to => drop(session, id, to)});
}

/** The list, and `draw` to bring it up to date. */
export function makeOrder (session) {
	const bar = h("div", {class: "picked-bar"},
		h("strong"),
		h("button", {type: "button", class: "button", onclick: () => pTypeAmount(session, [...session.ui.picked])}, "Damage and healing"),
		h("button", {type: "button", class: "text-button", onclick: () => { session.ui.picked.clear(); session.show(); }}, "Clear"),
	);
	const list = h("ol", {class: "order"});
	/** What each row shows, as text. */
	let looks = [];

	const draw = () => {
		const {ui: {picked}, table: {fighters}, shown} = session;
		for (const id of picked) if (!session.fighter(id)) picked.delete(id);
		bar.hidden = !picked.size;
		bar.firstChild.textContent = `${picked.size} selected`;
		const isOn = isPicking(session);
		list.classList.toggle("is-picking", isOn);
		const rows = fighters.map(it => lookAt(session, it, {isOn, shown}));
		const before = looks;
		looks = rows.map(it => JSON.stringify(it));
		rows.forEach((it, i) => {
			if (looks[i] === before[i]) return;
			const row = drawRow(session, it);
			if (list.children[i]) list.children[i].replaceWith(row);
			else list.append(row);
		});
		while (list.children.length > rows.length) list.lastChild.remove();
	};
	return {el: h("section", {"class": "order-pane", "data-scroll": "order"}, bar, list), draw};
}
