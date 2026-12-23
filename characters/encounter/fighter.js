import {drawAbilities, drawSkills} from "../creature.js";
import {checksOf, chipsOf, drawChecks, drawChips, effectButton} from "./effects.js";
import {drawCost, drawPart} from "./act.js";
import {drawEditor, startEditing} from "./edit.js";
import {factList, glyph, segments, signed} from "../view.js";
import {h, icon, iconButton, menuButton} from "../../tools/shared/dom.js";
import {layout, setLayout} from "./layout.js";
import {LEGENDARY} from "../model/encounter/uses.js";
import {askAmount} from "./amount.js";
import {drawHitPointBar} from "../hit-points.js";
import {drawSpells} from "./spells.js";
import {menuOf} from "./change.js";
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
	const casts = parts.filter(it => it.spells?.groups.length);
	const drawUnits = units => units.map(unit => [unit, parts.filter(it => it.unit === unit && !casts.includes(it))]).filter(([, list]) => list.length).map(([unit, list]) => h("section", {class: "part"},
		h("h3", {}, useMark(unit, {label: LABELS[unit]}), unit === "other" && drawCost(session, fighter, {key: LEGENDARY, max: fighter.legendary}, LABELS.other)),
		list.map(it => drawPart(session, fighter, it)),
	));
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
			h("div", {}, drawUnits(["action", "bonus", "reaction", "other"]), casts.map(it => drawSpells(session, fighter, it))),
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
	const {id, name, kind, player, hero, ac, hp, left, temp, speed, isDown, isChanged, isMissing} = it;
	if (session.ui.editing?.id === id && !isMissing) return drawEditor(session, it);
	return [
		h("header", {class: "fighter-head"},
			iconButton("back", "Back to the list", () => { session.ui.isOpen = false; session.show(); }, {class: "icon-button fighter-back"}),
			tokenOf(it, "head"),
			h("div", {}, h("h2", {}, name), h("p", {class: "hint"}, hero ? player || "Player's character" : [kind, isChanged && "changed"].filter(Boolean).join(" · "))),
			!hero && !isMissing && iconButton("edit", "Change its numbers and texts", () => startEditing(session, id), {"data-key": `${pane}/edit`}),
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
		h("div", {class: "effects"},
			drawChips(session, id, chipsOf(session, id)),
			drawChecks(session, it, checksOf(session, id)),
			effectButton(session, id, [icon("add"), "Condition, spell or tag"], {"class": "text-button add-effect", "title": "Condition, spell or tag (E)", "data-key": `${pane}/add-effect`}),
		),
		hero ? drawHero(it) : drawCreature(session, it, pane),
	];
}
