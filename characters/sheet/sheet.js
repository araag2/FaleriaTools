import {TABS, drawCards} from "./cards.js";
import {drawHead, pChangeHitPoints} from "./head.js";
import {glyph, redraw} from "../view.js";
import {h, icon, iconButton, menuButton, toast} from "../../tools/shared/dom.js";
import {addSpells} from "./spells.js";
import {hitPointsOf} from "../model/play.js";
import {levelDown} from "../model/levels.js";
import {themeButton} from "../../tools/shared/theme.js";

function takeLevelBack (session) {
	const {level} = session.sheet;
	session.change(levelDown);
	toast(`Level ${level} is gone. What you picked for it comes back with it.`, ["Undo", () => session.undo()]);
}

/** The character sheet: a bar with the tabs, the character's state, and the cards of the open tab. Gives the function that draws it again after a change. */
export function showSheet (root, session, {go, id}) {
	const tabs = h("nav", {class: "tabs", ariaLabel: "Parts of the sheet"});
	const shortHead = h("button", {type: "button", class: "short-head", title: "Hit points", onclick: () => pChangeHitPoints(session)});
	const undo = iconButton("undo", "Undo", () => session.undo());
	const head = h("section", {class: "sheet-head"});
	const cards = h("div", {class: "cards"});

	const shownTabs = () => TABS.filter(it => it.isShown?.(session) ?? true);
	const current = () => shownTabs().find(it => it.id === session.character.view.tab) ?? TABS[0];
	const open = tab => {
		session.look(view => { view.tab = tab.id; });
		// The cards of another tab start at the top, below the bar
		const top = head.getBoundingClientRect().bottom + scrollY - bar.offsetHeight;
		if (scrollY > top) scrollTo(0, top);
	};
	const bar = h("header", {class: "bar"},
		iconButton("back", "Your characters", () => go()),
		shortHead,
		tabs,
		undo,
		themeButton(),
		menuButton(icon("more"), () => [
			["Edit choices", () => go(id, "create")],
			!!session.character.levels.length && [`Take back level ${session.character.levels.length}`, () => takeLevelBack(session)],
			!session.sheet.spellcasting.sources.length && ["Add a spell", () => addSpells(session)],
			[session.character.view.isRollOff ? "Roll dice by tapping numbers" : "Don't roll dice in the app", () => session.look(view => { view.isRollOff = !view.isRollOff; })],
			["Export as a file", () => session.store.pExport(id)],
		], {class: "icon-button", title: "More", ariaLabel: "More"}),
	);

	const draw = ({isTyping = false} = {}) => {
		const {character, sheet} = session;
		const tab = current();
		undo.disabled = !session.canUndo;
		shortHead.replaceChildren(h("span", {}, character.name || "Unnamed"), h("b", {}, glyph("heart"), hitPointsOf(character, sheet)));
		redraw(tabs, shownTabs().map(it => h("button", {"type": "button", "ariaCurrent": it === tab ? "page" : null, "data-key": `tab/${it.id}`, "onclick": () => open(it)}, glyph(it.sign), h("span", {}, it.label))));
		head.className = `sheet-head is-${tab.id}`;
		redraw(head, drawHead(session, {go, id}));
		if (isTyping && cards.contains(document.activeElement)) return; // what is typed in stays as it is
		cards.className = `cards is-${tab.id}`;
		cards.dataset.part = character.view.turn ?? "action"; // what a phone shows of the round
		drawCards(cards, session, tab);
	};

	root.replaceChildren(h("div", {class: "sheet"}, bar, head, h("main", {}, cards)));
	// On a phone, the name and hit points move to the bar once the header is out of sight
	new IntersectionObserver(([it]) => bar.classList.toggle("is-below", !it.isIntersecting), {rootMargin: "-60px 0px 0px"}).observe(head);
	draw();
	scrollTo(0, 0);
	return draw;
}
