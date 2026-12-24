import {colored, symbol} from "../../tools/shared/symbols.js";
import {fill, glyph, makeRows} from "../view.js";
import {h, iconButton} from "../../tools/shared/dom.js";
import {drawHitPointBar} from "../hit-points.js";
import {isCode, receive} from "../live.js";
import {isOurPicture} from "../texts.js";
import {paint} from "../looks.js";
import {readView} from "../model/encounter/player-view.js";
import {themeButton} from "../../tools/shared/theme.js";
import {tokenOf} from "./token.js";

/** What players see of a fight, on their own device or on a second screen: sharing.js sends it. */

/** What to say while there is nothing to show: [title, text]. */
const WAITING = {
	connecting: ["Connecting...", "This only takes a moment."],
	on: ["No fight at the moment", "You are connected: the next one shows up here by itself."],
	away: ["Your DM isn't here yet", "Leave this page open: the fight shows up here as soon as your DM shares it."],
	trouble: ["There is no connection", "This page keeps trying. If it never works, your network may not allow it: try another one, such as mobile data."],
	wrong: ["This link isn't complete", "Ask your DM to send it again."],
};
/** The same in short, above what was seen last. */
const LOST = {connecting: "Connecting again...", away: "Your DM isn't connected at the moment. This is what you saw last.", trouble: "The connection is lost. Trying again..."};

function drawEffect ({kind, sign, name, color, isHeld}) {
	const el = h("span", {class: `effect is-${kind}`, title: isHeld ? `Concentrating on ${name}` : name}, isHeld ? symbol("use", "concentration") : symbol("condition", sign), name);
	if (kind === "tag") return paint(el, color);
	return isHeld ? colored(el, "use", "concentration") : colored(el, "condition", sign);
}

const drawHp = ({hp, state}) => h("span", {class: "seat-hp"},
	hp?.left !== undefined && h("span", {}, h("b", {}, hp.left), ` / ${hp.max}`, !!hp.temp && h("em", {title: "Temporary hit points"}, `+${hp.temp}`)),
	hp && (hp.share === undefined ? drawHitPointBar(hp.left, hp.max) : drawHitPointBar(hp.share, 1)),
	!!state && h("span", {"class": "seat-state", "data-state": state}, state),
);

const isOver = ({state}) => state === "Down" || state === "Dead";
const drawSeat = ({isCurrent, ...it}) => h("li", {class: `seat is-${it.side} ${isCurrent ? "is-current" : ""} ${isOver(it) ? "is-over" : ""}`, ariaCurrent: isCurrent ? "true" : null},
	h("span", {class: "seat-turn", title: "Initiative"}, it.initiative ?? "–"),
	tokenOf(it, "table"),
	h("strong", {}, it.name),
	it.ac !== null && h("span", {class: "seat-ac", title: "Armor class"}, glyph("shield-halved"), it.ac),
	drawHp(it),
	it.effects.length > 0 && h("span", {class: "effects"}, it.effects.map(drawEffect)),
);

/** Who comes after the one whose turn it is. */
function nextOf ({fighters, turn}) {
	const i = fighters.findIndex(it => it.id === turn);
	return [...fighters.slice(i + 1), ...fighters.slice(0, Math.max(0, i))].find(it => !isOver(it)) ?? null;
}

/** Show what is shared under a code. Gives the function to stop. */
export function showTable (root, code, {go}) {
	let view = null;
	let state = isCode(code) ? "connecting" : "wrong";
	let turnWas = null;
	const sign = h("span", {class: "table-state"}, h("i", {}), h("span", {}));
	const note = h("p", {class: "table-lost", role: "status"});
	const now = h("section", {class: "table-now", ariaLive: "polite"});
	const list = h("ol", {class: "seats"});
	const drawSeats = makeRows(list, drawSeat);
	const waiting = h("section", {class: "table-waiting"});
	const page = h("main", {class: "table"},
		h("header", {class: "bar"}, iconButton("back", "Your characters", () => go()), sign, themeButton()),
		note,
		waiting,
		now,
		list,
	);

	const draw = () => {
		sign.className = `table-state is-${state}`;
		sign.lastChild.textContent = state === "on" ? "Live" : state === "connecting" ? "Connecting" : "Not connected";
		page.classList.toggle("is-lost", state !== "on");
		for (const it of [now, list]) it.hidden = !view;
		waiting.hidden = !!view;
		note.hidden = !view || state === "on";
		note.textContent = LOST[state] ?? "";
		if (!view) {
			const [title, text] = WAITING[state];
			fill(waiting, state === "connecting" ? h("span", {class: "spinner"}) : glyph(state === "on" ? "hourglass-half" : "tower-broadcast"), h("h1", {}, title), h("p", {}, text));
			document.title = "Faleria Encounters";
			return;
		}
		const current = view.fighters.find(it => it.id === view.turn) ?? null;
		const next = nextOf(view);
		fill(now,
			!!current && tokenOf(current, "table-now"),
			h("div", {}, h("p", {}, `Round ${view.round}`), h("h1", {}, current?.name ?? "The fight begins"), !!next && h("p", {}, "Next: ", h("b", {}, next.name))),
		);
		drawSeats(view.fighters.map(it => ({...it, isCurrent: it === current})));
		document.title = `${current?.name ?? "Round 1"} · Faleria Encounters`;
		if (view.turn !== turnWas) list.querySelector(".is-current")?.scrollIntoView({block: "center", behavior: "smooth"});
		turnWas = view.turn;
	};
	root.replaceChildren(page);
	draw();
	if (state === "wrong") return () => {};
	return receive(code, {
		onText: txt => {
			try { view = readView(JSON.parse(txt).view, isOurPicture); } catch { return; }
			draw();
		},
		onState: to => {
			state = to;
			draw();
		},
	});
}
