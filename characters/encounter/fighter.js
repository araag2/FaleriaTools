import {drawAbilities, drawNumbers, drawSkills} from "../creature.js";
import {factList, glyph, segments, signed} from "../view.js";
import {h, icon, iconButton, menuButton} from "../../tools/shared/dom.js";
import {pTypeAmount, rollPart} from "./result.js";
import {drawHitPointBar} from "../hit-points.js";
import {menuOf} from "./change.js";
import {rollCheck} from "../rolls.js";
import {toText} from "../texts.js";
import {tokenOf} from "./token.js";
import {useMark} from "../marks.js";

/** The fighter that the DM looks at: its numbers, and what it can do. A click on something rolls all of it at once. */

const LABELS = {other: "Legendary actions", passive: "Traits"};

/** With Shift, a roll has advantage, and with Ctrl disadvantage, whatever is set above. */
const modeOf = ({ui}, evt) => evt.shiftKey ? "Advantage" : evt.ctrlKey || evt.metaKey ? "Disadvantage" : ui.mode;

/** The name rolls, if there is something to roll, and the arrow opens the text. */
function drawPart (session, fighter, part) {
	const {openParts} = session.ui;
	const canRoll = part.hit != null || !!part.damage || !!part.save;
	// All of a kind share what is open. An action without numbers, such as Multiattack, says all in its text
	const key = `${fighter.base}/${part.id}`;
	const isUsuallyOpen = !!session.encounter.view.isTextShown || (!canRoll && part.unit !== "passive");
	const isOpen = isUsuallyOpen !== openParts.has(key);
	const toggle = () => {
		openParts[openParts.has(key) ? "delete" : "add"](key);
		session.show();
	};
	// "Fire Breath (Recharge 5–6)"
	const [, title, note] = /^(.+?) \((.+)\)$/.exec(part.name) ?? [null, part.name];
	const name = h("span", {class: "line-name"}, title, !!note && h("small", {}, note));
	return h("div", {class: `feature act ${canRoll ? "can-roll" : ""}`},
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

function drawCreature (session, fighter) {
	const {ui, encounter} = session;
	const {parts, facts, isMissing} = fighter;
	if (isMissing) return h("p", {class: "warning"}, "This creature isn't in the books any more, or its book can't be loaded without internet.");
	const setMode = to => { ui.mode = to; session.show(); };
	const play = {check: (label, bonus) => {
		rollCheck(`${fighter.name}: ${label}`, bonus, {mode: ui.mode});
		if (ui.mode) setMode(null);
	}};
	const drawUnits = units => units.map(unit => [unit, parts.filter(it => it.unit === unit)]).filter(([, list]) => list.length).map(([unit, list]) => h("section", {class: "part"}, h("h3", {}, useMark(unit, {label: LABELS[unit]})), list.map(it => drawPart(session, fighter, it))));
	return [
		drawAbilities(fighter, play),
		h("div", {class: "fighter-tools"},
			segments([["Disadvantage", [glyph("angles-down"), "Disadvantage"]], [null, "Normal"], ["Advantage", [glyph("angles-up"), "Advantage"]]], ui.mode, setMode, {key: "mode"}),
			!!parts.length && h("button", {"type": "button", "class": "text-button", "data-key": "texts", "onclick": () => { ui.openParts.clear(); session.look(view => { view.isTextShown = !view.isTextShown; }); }}, encounter.view.isTextShown ? "Hide texts" : "Show all texts"),
		),
		h("div", {class: "fighter-parts"},
			h("div", {}, drawUnits(["action", "bonus", "reaction", "other"])),
			h("div", {}, drawUnits(["passive"]), drawSkills(fighter, play), !!facts?.length && factList(facts)),
		),
	];
}

export function drawFighter (session) {
	const it = session.shown;
	if (!it) return null;
	const {id, name, kind, player, hero, ac, hp, left, temp, speed, isDown} = it;
	return [
		h("header", {class: "fighter-head"},
			iconButton("back", "Back to the list", () => { session.ui.isOpen = false; session.show(); }, {class: "icon-button fighter-back"}),
			tokenOf(it, "head"),
			h("div", {}, h("h2", {}, name), h("p", {class: "hint"}, hero ? player || "Player's character" : kind)),
			menuButton(icon("more"), () => menuOf(session, it), {class: "icon-button", title: "More", ariaLabel: `More for ${name}`}),
		),
		h("div", {class: "fighter-numbers"},
			h("button", {"type": "button", "class": "tile", "title": "Damage and healing", "data-key": "shown/hp", "onclick": () => pTypeAmount(session, [id])},
				h("span", {}, glyph("heart"), "Hit points"),
				h("span", {class: "hp-value"}, h("b", {}, left), ` / ${hp}`, !!temp && h("em", {}, `+${temp} temporary`), isDown && h("em", {class: "is-down"}, "Down")),
				drawHitPointBar(left, hp),
			),
			h("div", {class: "tile"}, h("span", {}, glyph("shield-halved"), "Armor class"), h("b", {}, ac)),
			!!speed && h("div", {class: "tile is-speed"}, h("span", {}, glyph("person-running"), "Speed"), h("strong", {}, speed)),
		),
		hero ? drawHero(it) : drawCreature(session, it),
	];
}
