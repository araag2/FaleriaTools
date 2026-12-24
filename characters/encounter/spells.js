import {allCosts, canPay, keyOfSpell, spend} from "../model/encounter/uses.js";
import {canRoll, drawAct, drawCost} from "./act.js";
import {entriesOf, factsOf, shortSpell, toText} from "../texts.js";
import {factList, glyph, signed} from "../view.js";
import {h, icon, menuButton} from "../../tools/shared/dom.js";
import {sentence, spellLevelName} from "../model/rules.js";
import {drawNumbers} from "../creature.js";
import {addEffect} from "../model/encounter/effects.js";
import {effectOfSpell} from "./effects.js";
import {logEvent} from "../model/encounter/log.js";
import {modeOf} from "./dice.js";
import {rollPart} from "./result.js";
import {signOfSpell} from "./signs.js";
import {spellAsPart} from "../model/monster-spells.js";
import {useMark} from "../marks.js";

/**
 * The spells of a monster, by how often it can cast them. A click casts one: it rolls what there is to roll, spends the use or the slot,
 * starts to concentrate on it if it has to, and is in the log.
 */

/** `costs` are as in uses.js, and `held` is what it concentrates on then, or null. */
function cast (session, fighter, {part, costs, name, mode, held}) {
	const follow = !costs.length && !held ? null : it => {
		spend(it, fighter.id, costs);
		if (held) addEffect(it, session.table, held);
	};
	if (canRoll(part)) return rollPart(session, fighter, part, mode, follow);
	session.change(it => {
		follow?.(it);
		logEvent(it, session.table, `casts ${name}`, {by: fighter.id});
	});
}

/** With slots, a spell can be cast at a higher level. */
function drawHigher (session, fighter, {id, name, unit, groups, partAt, costFor, held}) {
	const items = () => groups.map(group => {
		const cost = costFor(group);
		return [`With a ${spellLevelName(group.level)} slot (${group.max - (fighter.used[cost.key] ?? 0)} left)`, () => cast(session, fighter, {part: partAt(group.level), costs: allCosts(cost, unit), name: `${name} at ${spellLevelName(group.level)}`, mode: session.ui.mode, held})];
	});
	return menuButton(glyph("angles-up"), items, {"class": "icon-button", "title": "Cast it with a higher slot", "ariaLabel": `Cast ${name} with a higher slot`, "data-key": `higher/${id}`});
}

function drawSpell (session, fighter, part, group, spell) {
	const {casting, groups} = part.spells;
	const ent = spell.ref && session.books.get("spell", spell.ref);
	// The spells of the books come a moment after the page
	const isWaiting = !!spell.ref && !session.books.isLoaded("spell");
	const id = `${part.id}/${spell.ref ?? spell.name}`;
	const name = ent?.name ?? sentence(spell.name);
	const {isConcentration, time, unit} = ent ? shortSpell(ent) : {};
	const costFor = it => it.max ? {key: keyOfSpell(part, it, spell), max: it.max, by: 1} : null;
	const partAt = level => ent ? spellAsPart(ent, {casting, id, level: level || undefined}) : {id, name};
	const cost = costFor(group);
	const costs = allCosts(cost, unit);
	const usual = partAt(spell.level ?? group.level);
	const held = isConcentration ? effectOfSpell(session, ent, fighter.id) : null;
	const higher = ent?.entriesHigherLevel && group.level ? groups.filter(it => it.level > group.level && it.max) : [];
	return drawAct(session, {
		key: `${fighter.base}/${id}`,
		id,
		name,
		note: [usual.times > 1 && `${usual.times} attacks`, spell.level > ent?.level ? spellLevelName(spell.level) : !spell.level && spell.note, (unit === "bonus" || unit === "reaction") && time].filter(Boolean).join(" · "),
		sign: ent && signOfSpell(ent),
		marks: [isConcentration && useMark("concentration", {isShort: true}), drawNumbers(fighter, usual)],
		act: isWaiting ? null : evt => cast(session, fighter, {part: usual, costs, name, mode: modeOf(session, evt), held}),
		points: cost && group.isEach && drawCost(session, fighter, cost, name),
		isSpent: !canPay(fighter, costs),
		tools: !!higher.length && drawHigher(session, fighter, {id, name, unit, groups: higher, partAt, costFor, held}),
		drawText: ent ? () => [factList(factsOf("spell", ent)), toText(entriesOf(ent)), !!ent.entriesHigherLevel && toText(ent.entriesHigherLevel)] : null,
	});
}

/** `part` is one of its parts that has `spells`. */
export function drawSpells (session, fighter, part) {
	const {casting, groups} = part.spells;
	const {openParts} = session.ui;
	const key = `${fighter.base}/${part.id}/header`;
	const isOpen = openParts.has(key);
	const toggle = () => {
		openParts[isOpen ? "delete" : "add"](key);
		session.show();
	};
	return h("section", {"class": "part spells", "data-part": part.id},
		h("header", {},
			h("h3", {}, h("button", {"type": "button", "ariaExpanded": `${isOpen}`, "title": "Read its text", "data-key": `spells/${part.id}`, "onclick": toggle}, glyph("wand-sparkles"), part.name, icon("open"))),
			h("span", {class: "hint"}, `Save DC ${casting.dc}, ${signed(casting.attack)} to hit`),
		),
		isOpen && toText(part.entries),
		groups.map(group => h("div", {class: `spell-group ${session.books.isLoaded("spell") ? "" : "is-waiting"}`},
			h("h4", {}, group.label, !!group.max && !group.isEach && drawCost(session, fighter, {key: keyOfSpell(part, group, {}), max: group.max}, `${part.name}, ${group.label}`)),
			h("div", {class: "spell-list"}, group.spells.map(it => drawSpell(session, fighter, part, group, it))),
		)),
	);
}
