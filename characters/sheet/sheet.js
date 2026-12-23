import {h, icon, iconButton, menuButton, pAsk} from "../../tools/shared/dom.js";
import {showNumber} from "../details.js";
import {gainTemporary, heal, hitPointsOf, takeDamage} from "../model/play.js";
import {glyph, portrait, redraw, signed} from "../view.js";
import {CARDS, drawCard} from "./cards.js";

/** The cards of the Main tab, in columns. On a phone they come below each other. */
const MAIN = [["abilities", "skills"], ["attacks", "uses", "spells", "items"], ["features", "proficiencies"]];

/** The character sheet. Gives the function that draws it again after a change. */
export function showSheet (root, session, {go, id}) {
	const bar = h("header", {class: "bar"});
	const head = h("section", {class: "sheet-head"});
	const cards = h("div", {class: "cards"});
	const draw = () => {
		redraw(bar, drawBar(session, {go, id}));
		redraw(head, drawHead(session, {go, id}));
		redraw(cards, MAIN.map(column => h("div", {class: "column"}, column.filter(it => CARDS[it].isShown?.(session) ?? true).map(it => drawCard(it, session)))));
	};
	root.replaceChildren(h("div", {class: "sheet"}, bar, head, h("main", {}, cards)));
	draw();
	scrollTo(0, 0);
	return draw;
}

const drawBar = (session, {go, id}) => [
	iconButton("back", "Your characters", () => go()),
	h("span", {class: "bar-title"}, "Your characters"),
	iconButton("undo", "Undo", () => session.undo(), {"disabled": !session.canUndo, "data-key": "undo"}),
	menuButton(icon("more"), () => [
		["Edit choices", () => go(id, "create")],
		["Export as a file", () => session.store.pExport(id)],
	], {class: "icon-button", title: "More", ariaLabel: "More"}),
];

function drawHead (session, {go, id}) {
	const {character, sheet} = session;
	const left = sheet.choices.filter(it => it.missing).length;
	const tile = (sign, label, total, opts) => h("button", {type: "button", class: "tile", onclick: () => showNumber(label, total, opts)}, h("span", {class: "tile-label"}, glyph(sign), label), h("b", {}, opts?.isPlain ? total.value : signed(total.value)));
	return [
		h("div", {class: "who"},
			portrait(character.details.picture, character.name),
			h("div", {},
				h("h1", {}, character.name || "Unnamed character"),
				h("p", {}, sheet.title),
				h("p", {class: "hint"}, [sheet.race?.name, sheet.background?.name].filter(Boolean).join(" · ")),
				!!left && h("button", {type: "button", class: "text-button to-choose", onclick: () => go(id, "create")}, `${left} left to choose`, icon("open")),
			),
		),
		drawHitPoints(session),
		h("div", {class: "tiles"},
			tile("shield-halved", "Armor class", sheet.ac, {isPlain: true}),
			tile("bolt", "Initiative", sheet.initiative),
			tile("person-running", "Speed", sheet.speeds.walk, {isPlain: true}),
			h("div", {class: "tile"}, h("span", {class: "tile-label"}, glyph("star"), "Proficiency"), h("b", {}, signed(sheet.prof))),
		),
	];
}

function drawHitPoints (session) {
	const {character, sheet} = session;
	const {temp} = character.state;
	const max = Math.max(0, sheet.hp.value);
	const now = hitPointsOf(character, sheet);
	const share = max ? now / max : 0;
	const bar = h("div", {class: `hp-bar ${share <= 0.25 ? "is-low" : share <= 0.5 ? "is-half" : ""}`}, h("span"));
	bar.style.setProperty("--share", share);
	return h("div", {class: "hp"},
		iconButton("less", "1 damage", () => session.change(it => takeDamage(it, sheet, 1)), {"disabled": !now && !temp, "data-key": "hp-less"}),
		h("button", {type: "button", class: "hp-main", title: "Damage, healing and temporary hit points", onclick: () => pChangeHitPoints(session)},
			h("span", {class: "hp-label"}, glyph("heart"), "Hit points"),
			h("span", {class: "hp-value"}, h("b", {}, now), h("span", {}, ` / ${max}`), !!temp && h("em", {}, `+${temp} temporary`)),
			bar,
		),
		iconButton("add", "Heal 1", () => session.change(it => heal(it, sheet, 1)), {"disabled": now === max, "data-key": "hp-more"}),
	);
}

async function pChangeHitPoints (session) {
	const input = h("input", {type: "text", inputMode: "numeric", placeholder: "0", ariaLabel: "How many", class: "big-number", autocomplete: "off"});
	const how = await pAsk({
		title: "Hit points",
		content: h("div", {}, input, h("button", {type: "button", class: "text-button", onclick: () => showNumber("Hit point maximum", session.sheet.hp, {isPlain: true})}, `The maximum is ${session.sheet.hp.value}`)),
		buttons: [["temporary", "Temporary"], ["heal", "Heal", "main"], ["damage", "Damage", "danger"]],
		check: () => /^\d{1,4}$/.test(input.value.trim()) ? "" : "Enter a number.",
	});
	if (!how) return;
	const amount = Number(input.value);
	session.change(it => how === "damage" ? takeDamage(it, session.sheet, amount) : how === "heal" ? heal(it, session.sheet, amount) : gainTemporary(it, amount));
}
