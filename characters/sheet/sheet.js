import {drawArrange, dragTab} from "./arrange.js";
import {drawCards, tabsFor} from "./cards.js";
import {drawHead, pChangeHitPoints} from "./head.js";
import {distanceItem, glyph, redraw} from "../view.js";
import {h, icon, iconButton, menuButton} from "../../tools/shared/dom.js";
import {addSpells} from "./spells.js";
import {offerTour, startTour} from "../tour.js";
import {hitPointsOf} from "../model/play.js";
import {levelDown} from "../model/levels.js";
import {showGuide} from "../guide.js";
import {showRolls} from "../rolls.js";
import {tabGlyph} from "../looks.js";
import {themeButton} from "../../tools/shared/theme.js";

function takeLevelBack (session) {
	const {level} = session.sheet;
	session.change(levelDown);
	session.offerUndo(`Level ${level} is gone. What you picked for it comes back with it.`);
}

/** The character sheet: a bar with the tabs, the character's state, and the cards of the open tab. Gives the function that draws it again after a change. */
export function showSheet (root, session, {go, id}) {
	const tabs = h("nav", {"class": "tabs", "ariaLabel": "Parts of the sheet", "data-tour": "tabs"});
	const shortHead = h("button", {type: "button", class: "short-head", title: "Hit points", onclick: () => pChangeHitPoints(session)});
	const rolls = h("button", {type: "button", class: "icon-button", title: "Your last rolls", ariaLabel: "Your last rolls", onclick: showRolls}, glyph("dice-d20"));
	const undo = iconButton("undo", "Undo", () => session.undo());
	const offer = h("div", {class: "offer"});
	const head = h("section", {class: "sheet-head"});
	const cards = h("div", {class: "cards"});

	const {ui} = session;
	ui.isArranging = false;
	const arrange = is => {
		ui.isArranging = is;
		draw();
		scrollTo(0, 0);
	};

	const shownTabs = () => tabsFor(session, {isWithHidden: ui.isArranging});
	const current = () => shownTabs().find(it => it.id === session.character.view.tab) ?? shownTabs()[0];
	const open = tab => {
		session.openTab(tab.id);
		// The cards of another tab start at the top, below the bar
		const top = head.getBoundingClientRect().bottom + scrollY - bar.offsetHeight;
		if (scrollY > top) scrollTo(0, top);
	};
	/** A tour starts where most of it is, if the player still has that tab. */
	const tourOf = (id, tour) => {
		arrange(false);
		const tab = shownTabs().find(it => it.id === id);
		if (tab) open(tab);
		startTour(tour);
	};
	const TOURS = {main: "sheet", round: "combat"};
	const bar = h("header", {class: "bar"},
		iconButton("back", "Your characters", () => go()),
		shortHead,
		tabs,
		rolls,
		undo,
		themeButton(),
		menuButton(icon("more"), () => [
			["Edit choices", () => go(id, "create")],
			!ui.isArranging && ["Arrange cards and tabs", () => arrange(true)],
			!!session.character.levels.length && [`Take back level ${session.character.levels.length}`, () => takeLevelBack(session)],
			!session.sheet.spellcasting.sources.length && ["Add a spell", () => addSpells(session)],
			[session.isRollOff ? "Roll dice by tapping numbers" : "Don't roll dice in the app", () => session.look(view => { view.isRollOff = !view.isRollOff; })],
			distanceItem(),
			["Export as a file", () => session.store.pExport(id)],
			["How it works", () => showGuide([["Tour of the sheet", () => tourOf("main", "sheet")], ["Tour of combat", () => tourOf("round", "combat")]])],
		], {"class": "icon-button", "title": "More", "ariaLabel": "More", "data-tour": "more"}),
	);

	const draw = ({isTyping = false} = {}) => {
		const {character, sheet} = session;
		const {isArranging} = ui;
		const tab = current();
		const drawTab = it => {
			const el = h("button", {"type": "button", "class": it.isHidden ? "is-hidden" : "", "ariaCurrent": it.id === tab.id ? "page" : null, "data-key": `tab/${it.id}`, "data-tour": `tab-${it.id}`, "data-drop": isArranging && `tab/${it.id}`, "onclick": () => open(it)}, tabGlyph(it), h("span", {}, it.label));
			return isArranging ? dragTab(session, el, it) : el;
		};
		undo.disabled = !session.canUndo;
		rolls.hidden = session.isRollOff;
		shortHead.replaceChildren(h("span", {}, character.name || "Unnamed"), h("b", {}, glyph("heart"), hitPointsOf(character, sheet)));
		redraw(tabs, shownTabs().map(drawTab));
		const {offsetLeft, offsetWidth} = tabs.querySelector("[aria-current]");
		if (offsetLeft < tabs.scrollLeft || offsetLeft + offsetWidth > tabs.scrollLeft + tabs.clientWidth) tabs.scrollLeft = offsetLeft - (tabs.clientWidth - offsetWidth) / 2;
		head.className = `sheet-head is-${tab.id}`;
		head.hidden = isArranging;
		offer.replaceChildren((!isArranging && TOURS[tab.id] && offerTour(TOURS[tab.id])) || "");
		redraw(head, drawHead(session, {go, id}));
		if (isTyping && cards.contains(document.activeElement)) return; // what is typed in stays as it is
		if (isArranging) {
			cards.className = "arrange";
			return redraw(cards, drawArrange(session, tab, {open, done: () => arrange(false)}));
		}
		cards.className = `cards is-${tab.id}`;
		cards.dataset.part = character.view.turn ?? "action"; // what a phone shows of the round
		drawCards(cards, session, tab);
	};

	root.replaceChildren(h("div", {class: "sheet"}, bar, offer, head, h("main", {}, cards)));
	// On a phone, the name and hit points move to the bar once the header is out of sight
	new IntersectionObserver(([it]) => bar.classList.toggle("is-below", !it.isIntersecting), {rootMargin: "-60px 0px 0px"}).observe(head);
	draw();
	scrollTo(0, 0);
	return draw;
}
