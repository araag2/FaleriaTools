import {checksOf, chipsOf, drawChecks, drawChips, effectButton} from "./effects.js";
import {drawCost, drawPart} from "./act.js";
import {drawDeath} from "./death.js";
import {drawDefenses, drawScores, drawSkills, drawVitals} from "./numbers.js";
import {drawEditor, startEditing} from "./edit.js";
import {canBeInLair} from "../model/encounter/lair.js";
import {factList, glyph, segments, signed} from "../view.js";
import {h, icon, iconButton, menuButton} from "../../tools/shared/dom.js";
import {layout, setLayout} from "./layout.js";
import {LEGENDARY} from "../model/encounter/uses.js";
import {drawPhases} from "./phases.js";
import {drawSpells} from "./spells.js";
import {hasReacted, reactionButton} from "./reaction.js";
import {menuOf} from "./change.js";
import {modeSwitch} from "./dice.js";
import {moveToLair} from "../model/encounter/turns.js";
import {rollCheck} from "./result.js";
import {statBlock} from "../texts.js";
import {colored, symbol} from "../../tools/shared/symbols.js";
import {tokenOf} from "./token.js";
import {useMark} from "../marks.js";

/** A fighter in full: its numbers, and what it can do. A click on something rolls all of it at once. */

const LABELS = {other: "Legendary actions", mythic: "Mythic actions", lair: "Lair actions", passive: "Traits"};
const ACTIVE = ["action", "bonus", "reaction", "other", "mythic", "lair"];

function drawHero (session, fighter) {
	const {player, level, passive, note, roll, isKnown} = fighter;
	const facts = [["Player", player], ["Level", level], ["Passive Perception", passive], ["Initiative", signed(roll.bonus)]].filter(([, val]) => val);
	const play = playOf(session, fighter);
	return [
		isKnown && [drawScores(fighter, play), drawDefenses(fighter), drawSkills(fighter, play)],
		factList(facts),
		!!note && h("p", {class: "own-note"}, note),
	];
}
/** What a click on one of its numbers does. */
const playOf = (session, fighter) => ({check: (label, bonus) => rollCheck(session, fighter, label, bonus, session.ui.mode)});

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

/** Whether it is in its lair, for creatures that have more there. */
const lairButton = (session, {id, isInLair, lair}, pane) => colored(h("button", {
	"type": "button",
	"class": "lair-button",
	"ariaPressed": `${isInLair}`,
	"title": isInLair ? "It is in its lair. Click if it isn't" : `Click if it is in its lair: ${lair ? "that has a turn on initiative 20" : "it can do more there"}`,
	"data-key": `${pane}/lair`,
	"onclick": () => session.change(it => moveToLair(it, session.table, id, !isInLair)),
}, symbol("use", "lair"), "In its lair"), "use", "lair");

/** What is already said elsewhere */
const SHOWN = ["Resistances", "Immunities", "Vulnerabilities"];

function drawCreature (session, fighter, pane) {
	const {id, parts, facts, phases, isMissing} = fighter;
	const {current} = session.table;
	const waiting = phases.find(it => it.isMythic && !it.isBegun);
	/** What stands next to a heading. */
	const drawMore = {
		other: () => drawCost(session, fighter, {key: LEGENDARY, max: fighter.legendary}, LABELS.other),
		mythic: () => h("span", {}, waiting ? `Only after ${waiting.name}` : "With its legendary actions"),
		lair: () => current?.isLair && current.of === id ? h("span", {class: "turn-mark"}, glyph("play"), "Now") : h("span", {}, "On initiative 20, not the same one twice in a row"),
	};
	if (isMissing) return h("p", {class: "warning"}, "This creature isn't in the books any more, or its book can't be loaded without internet.");
	if (layout.style === "book" && fighter.ent) return drawBook(fighter, pane);
	const play = playOf(session, fighter);
	const casts = parts.filter(it => it.spells?.groups.length);
	const drawUnits = units => units.map(unit => [unit, parts.filter(it => it.unit === unit && !casts.includes(it))]).filter(([, list]) => list.length).map(([unit, list]) => h("section", {"class": "part", "data-unit": unit},
		h("h3", {}, useMark(unit, {label: LABELS[unit]}), drawMore[unit]?.()),
		list.map(it => drawPart(session, fighter, it)),
	));
	return [
		drawScores(fighter, play),
		drawDefenses(fighter),
		h("div", {class: "fighter-parts"},
			h("div", {}, drawUnits(ACTIVE), casts.map(it => drawSpells(session, fighter, it))),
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
	const {id, name, kind, player, hero, isChanged, isHidden, isMissing} = it;
	if (session.ui.editing?.id === id && !isMissing) return drawEditor(session, it);
	return [
		h("header", {class: "fighter-head"},
			iconButton("back", "Back to the list", () => { session.ui.isOpen = false; session.show(); }, {class: "icon-button fighter-back"}),
			tokenOf(it, "head"),
			h("div", {class: "fighter-who"}, h("h2", {}, name, session.table.current?.id === id && h("span", {class: "turn-mark"}, glyph("play"), "Current turn")), h("p", {class: "hint"}, hero ? player || "Player's character" : [kind, isChanged && "changed", isHidden && "hidden from players"].filter(Boolean).join(" · "))),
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
		!!hero && it.isDown && drawDeath(session, it),
		it.phases.length > 0 && drawPhases(session, it),
		h("div", {class: "effects"},
			(it.isKnown || (!hero && !isMissing)) && modeSwitch(session, pane),
			reactionButton(session, {isUsed: hasReacted(it), find: () => session.fighter(id), key: pane, label: "Reaction", title: " (R)"}),
			canBeInLair(it) && lairButton(session, it, pane),
			drawChips(session, id, chipsOf(session, id)),
			drawChecks(session, it, checksOf(session, id)),
			effectButton(session, id, [icon("add"), "Effect"], {"class": "text-button add-effect", "title": "Condition, spell or tag (E)", "data-key": `${pane}/add-effect`}),
		),
		hero ? drawHero(session, it) : drawCreature(session, it, pane),
	];
}
