import {checksOf, chipsOf, drawChecks, drawChips, effectButton} from "./effects.js";
import {drawCost, drawPart} from "./act.js";
import {drawDefenses, drawScores, drawSkills, drawVitals} from "./numbers.js";
import {drawEditor, startEditing} from "./edit.js";
import {factList, glyph, segments, signed} from "../view.js";
import {h, icon, iconButton, menuButton} from "../../tools/shared/dom.js";
import {layout, setLayout} from "./layout.js";
import {LEGENDARY} from "../model/encounter/uses.js";
import {drawSpells} from "./spells.js";
import {hasReacted, reactionButton} from "./reaction.js";
import {menuOf} from "./change.js";
import {modeSwitch} from "./dice.js";
import {rollCheck} from "./result.js";
import {statBlock} from "../texts.js";
import {tokenOf} from "./token.js";
import {useMark} from "../marks.js";

/** A fighter in full: its numbers, and what it can do. A click on something rolls all of it at once. */

const LABELS = {other: "Legendary actions", passive: "Traits"};

function drawHero ({player, level, passive, note, roll}) {
	const facts = [["Player", player], ["Level", level], ["Passive Perception", passive], ["Initiative", signed(roll.bonus)]].filter(([, val]) => val);
	return [factList(facts), !!note && h("p", {class: "own-note"}, note)];
}

/** Drawn once, as it only changes with the creature. Each pane needs its own. */
const BLOCKS = new WeakMap();
function drawBook ({ent, base}, pane) {
	if (!BLOCKS.has(ent)) BLOCKS.set(ent, {});
	return BLOCKS.get(ent)[`${pane}/${base}`] ??= h("div", {class: "book-style"}, statBlock({...ent, name: base}));
}

const STYLES = [["short", "list", "Short", "What it can do, to roll with one click"], ["full", "align-left", "Text", "The same, with all texts open"], ["book", "book-open", "Book", "The stat block as the books print it"]];
const setStyle = (session, style) => {
	session.ui.openParts.clear();
	setLayout({style});
	session.show();
};
const styleSwitch = (session, pane) => segments(STYLES.map(([id, sign, label, title]) => [id, h("span", {title}, glyph(sign), h("span", {class: "style-name"}, label))]), layout.style, to => setStyle(session, to), {key: `${pane}/style`});

/** What is already said elsewhere */
const SHOWN = ["Resistances", "Immunities", "Vulnerabilities"];

function drawCreature (session, fighter, pane) {
	const {parts, facts, isMissing} = fighter;
	if (isMissing) return h("p", {class: "warning"}, "This creature isn't in the books any more, or its book can't be loaded without internet.");
	if (layout.style === "book" && fighter.ent) return drawBook(fighter, pane);
	const play = {check: (label, bonus) => rollCheck(session, fighter, label, bonus, session.ui.mode)};
	const casts = parts.filter(it => it.spells?.groups.length);
	const drawUnits = units => units.map(unit => [unit, parts.filter(it => it.unit === unit && !casts.includes(it))]).filter(([, list]) => list.length).map(([unit, list]) => h("section", {class: "part"},
		h("h3", {}, useMark(unit, {label: LABELS[unit]}), unit === "other" && drawCost(session, fighter, {key: LEGENDARY, max: fighter.legendary}, LABELS.other)),
		list.map(it => drawPart(session, fighter, it)),
	));
	return [
		drawScores(fighter, play),
		drawDefenses(fighter),
		h("div", {class: "fighter-parts"},
			h("div", {}, drawUnits(["action", "bonus", "reaction", "other"]), casts.map(it => drawSpells(session, fighter, it))),
			h("div", {}, drawUnits(["passive"]), drawSkills(fighter, play), factList((facts ?? []).filter(([label]) => !SHOWN.includes(label)))),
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
	const {id, name, kind, player, hero, isChanged, isMissing} = it;
	if (session.ui.editing?.id === id && !isMissing) return drawEditor(session, it);
	return [
		h("header", {class: "fighter-head"},
			iconButton("back", "Back to the list", () => { session.ui.isOpen = false; session.show(); }, {class: "icon-button fighter-back"}),
			tokenOf(it, "head"),
			h("div", {class: "fighter-who"}, h("h2", {}, name, session.table.current?.id === id && h("span", {class: "turn-mark"}, glyph("play"), "Current turn")), h("p", {class: "hint"}, hero ? player || "Player's character" : [kind, isChanged && "changed"].filter(Boolean).join(" · "))),
			h("div", {class: "fighter-corner"},
				!hero && !isMissing && (!!it.parts.length || !!it.ent) && styleSwitch(session, pane),
				h("span", {class: "fighter-buttons"},
					!hero && !isMissing && iconButton("edit", "Change its numbers and texts", () => startEditing(session, id), {"data-key": `${pane}/edit`}),
					h("button", {"type": "button", "class": "icon-button pin", "ariaPressed": `${isPinned(session, id)}`, "title": isPinned(session, id) ? "Unpin" : "Pin it, to keep it open next to others", "ariaLabel": "Pin", "data-key": `${pane}/pin`, "onclick": () => togglePin(session, id)}, glyph("thumbtack")),
					menuButton(icon("more"), () => menuOf(session, it), {class: "icon-button", title: "More", ariaLabel: `More for ${name}`}),
				),
			),
		),
		drawVitals(session, it, pane),
		h("div", {class: "effects"},
			!hero && !isMissing && modeSwitch(session, pane),
			reactionButton(session, {isUsed: hasReacted(it), find: () => session.fighter(id), key: pane, label: "Reaction", title: " (R)"}),
			drawChips(session, id, chipsOf(session, id)),
			drawChecks(session, it, checksOf(session, id)),
			effectButton(session, id, [icon("add"), "Effect"], {"class": "text-button add-effect", "title": "Condition, spell or tag (E)", "data-key": `${pane}/add-effect`}),
		),
		hero ? drawHero(it) : drawCreature(session, it, pane),
	];
}
