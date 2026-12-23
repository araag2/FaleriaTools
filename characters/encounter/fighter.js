import {drawAbilities, drawNumbers, drawSkills} from "../creature.js";
import {factList, glyph, segments, signed} from "../view.js";
import {h, icon, iconButton, menuButton} from "../../tools/shared/dom.js";
import {layout, setLayout} from "./layout.js";
import {rollCheck, rollPart} from "./result.js";
import {statBlock, toText} from "../texts.js";
import {askAmount} from "./amount.js";
import {drawHitPointBar} from "../hit-points.js";
import {menuOf} from "./change.js";
import {tokenOf} from "./token.js";
import {useMark} from "../marks.js";

/** A fighter in full: its numbers, and what it can do. A click on something rolls all of it at once. */

const LABELS = {other: "Legendary actions", passive: "Traits"};

/** With Shift, a roll has advantage, and with Ctrl disadvantage, whatever is set above. */
const modeOf = ({ui}, evt) => evt.shiftKey ? "Advantage" : evt.ctrlKey || evt.metaKey ? "Disadvantage" : ui.mode;

/** The name rolls, if there is something to roll, and the arrow opens the text. */
function drawPart (session, fighter, part) {
	const {openParts} = session.ui;
	const canRoll = part.hit != null || !!part.damage || !!part.save;
	// All of a kind share what is open. An action without numbers, such as Multiattack, says all in its text
	const key = `${fighter.base}/${part.id}`;
	const isUsuallyOpen = layout.style === "full" || (!canRoll && part.unit !== "passive");
	const isOpen = isUsuallyOpen !== openParts.has(key);
	const toggle = () => {
		openParts[openParts.has(key) ? "delete" : "add"](key);
		session.show();
	};
	// "Fire Breath (Recharge 5–6)"
	const [, title, note] = /^(.+?) \((.+)\)$/.exec(part.name) ?? [null, part.name];
	const name = h("span", {class: "line-name"}, title, !!note && h("small", {}, note));
	return h("div", {"class": `feature act ${canRoll ? "can-roll" : ""}`, "data-part": part.id},
		h("div", {class: "line"},
			canRoll
				? h("button", {"type": "button", "class": "act-main", "title": `Roll ${part.name}`, "data-key": `act/${part.id}`, "onclick": evt => rollPart(session, fighter, part, modeOf(session, evt))}, name, drawNumbers(fighter, part))
				: h("button", {"type": "button", "class": "act-main", "data-key": `act/${part.id}`, "onclick": toggle}, name),
			!!part.entries.length && iconButton("open", isOpen ? "Close the text" : "Read the text", toggle, {"ariaExpanded": `${isOpen}`, "data-key": `text/${part.id}`}),
		),
		isOpen && !!part.entries.length && h("div", {class: "feature-text"}, toText(part.entries)),
	);
}

function drawHero ({player, level, passive, note, roll}) {
	const facts = [["Player", player], ["Level", level], ["Passive Perception", passive], ["Initiative", signed(roll.bonus)]].filter(([, val]) => val);
	return [factList(facts), !!note && h("p", {class: "own-note"}, note)];
}

/** Drawn once, as it only changes with the creature. Each pane needs its own. */
const BLOCKS = new WeakMap();
function drawBook ({ent}, pane) {
	if (!BLOCKS.has(ent)) BLOCKS.set(ent, {});
	return BLOCKS.get(ent)[pane] ??= h("div", {class: "book-style"}, statBlock(ent));
}

const STYLES = [["short", "Short", "What it can do, to roll with one click"], ["full", "Texts", "The same, with all texts open"], ["book", "Book", "The stat block as the books print it"]];

const drawMode = (sign, name) => [glyph(sign), h("span", {class: "mode-name", title: name}, name)];

function drawCreature (session, fighter, pane) {
	const {ui} = session;
	const {parts, facts, isMissing} = fighter;
	if (isMissing) return h("p", {class: "warning"}, "This creature isn't in the books any more, or its book can't be loaded without internet.");
	const setMode = to => { ui.mode = to; session.show(); };
	const play = {check: (label, bonus) => {
		rollCheck(session, fighter, label, bonus, ui.mode);
	}};
	const drawUnits = units => units.map(unit => [unit, parts.filter(it => it.unit === unit)]).filter(([, list]) => list.length).map(([unit, list]) => h("section", {class: "part"}, h("h3", {}, useMark(unit, {label: LABELS[unit]})), list.map(it => drawPart(session, fighter, it))));
	const setStyle = style => {
		ui.openParts.clear();
		setLayout({style});
		session.show();
	};
	const isBook = layout.style === "book" && !!fighter.ent;
	return [
		!isBook && drawAbilities(fighter, play),
		h("div", {class: "fighter-tools"},
			segments([["Disadvantage", drawMode("angles-down", "Disadvantage")], [null, "Normal"], ["Advantage", drawMode("angles-up", "Advantage")]], ui.mode, setMode, {key: "mode"}),
			(!!parts.length || isBook) && segments(STYLES.map(([id, label, title]) => [id, h("span", {title}, label)]), layout.style, setStyle, {key: "style"}),
		),
		isBook ? drawBook(fighter, pane) : h("div", {class: "fighter-parts"},
			h("div", {}, drawUnits(["action", "bonus", "reaction", "other"])),
			h("div", {}, drawUnits(["passive"]), drawSkills(fighter, play), !!facts?.length && factList(facts)),
		),
	];
}

const isPinned = ({encounter: {view}}, id) => !!view.pins?.includes(id);
function togglePin (session, id) {
	const {pins = []} = session.encounter.view;
	// What was shown stays in its place, so that nothing jumps
	if (!pins.includes(id)) session.ui.kept = null;
	session.look(view => { view.pins = pins.includes(id) ? pins.filter(it => it !== id) : [...pins, id]; });
}

/** `pane` tells the places apart where one can be shown. */
export function drawFighter (session, it, pane) {
	const {id, name, kind, player, hero, ac, hp, left, temp, speed, isDown} = it;
	return [
		h("header", {class: "fighter-head"},
			iconButton("back", "Back to the list", () => { session.ui.isOpen = false; session.show(); }, {class: "icon-button fighter-back"}),
			tokenOf(it, "head"),
			h("div", {}, h("h2", {}, name), h("p", {class: "hint"}, hero ? player || "Player's character" : kind)),
			h("button", {"type": "button", "class": "icon-button pin", "ariaPressed": `${isPinned(session, id)}`, "title": isPinned(session, id) ? "Unpin" : "Pin it, to keep it open next to others", "ariaLabel": "Pin", "data-key": `${pane}/pin`, "onclick": () => togglePin(session, id)}, glyph("thumbtack")),
			menuButton(icon("more"), () => menuOf(session, it), {class: "icon-button", title: "More", ariaLabel: `More for ${name}`}),
		),
		h("div", {class: "fighter-numbers"},
			h("button", {"type": "button", "class": "tile", "title": "Damage and healing", "data-key": `${pane}/hp`, "onclick": evt => askAmount(session, [id], evt.currentTarget)},
				h("span", {}, glyph("heart"), "Hit points"),
				h("span", {class: "hp-value"}, h("b", {}, left), ` / ${hp}`, !!temp && h("em", {}, `+${temp} temporary`), isDown && h("em", {class: "is-down"}, "Down")),
				drawHitPointBar(left, hp),
			),
			h("div", {class: "tile"}, h("span", {}, glyph("shield-halved"), "Armor class"), h("b", {}, ac)),
			!!speed && h("div", {class: "tile is-speed"}, h("span", {}, glyph("person-running"), "Speed"), h("strong", {}, speed)),
		),
		hero ? drawHero(it) : drawCreature(session, it, pane),
	];
}
