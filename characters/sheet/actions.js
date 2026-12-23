import {canBeUsed, drawFeature, featuresFor} from "./features.js";
import {checkButton, diceButton} from "../rolls.js";
import {h, icon} from "../../tools/shared/dom.js";
import {showDetails, showEntry} from "../details.js";
import {TURN} from "../model/round.js";
import {attack} from "./use.js";
import {drawSpellRow} from "./spells.js";
import {drawUses} from "./uses.js";
import {shortSpell} from "../texts.js";
import {showItem} from "./items.js";
import {signed} from "../view.js";
import {useMark} from "../marks.js";

/** Attacks, and what can be done with an action, a bonus action or a reaction. */

/* ----- Attacks ----- */

export function showAttack (session, {id, name}) {
	const part = (title, total) => h("section", {class: "attack-part"}, h("h3", {}, title), h("ul", {class: "number-parts"}, [...total.parts.map(([from, val]) => [from, signed(val)]), ...total.dice, ...total.modes].map(([from, val]) => h("li", {}, h("span", {}, from), h("b", {}, val)))));
	const get = () => session.sheet.attacks.find(it => it.id === id);
	showDetails({title: name,
		draw: () => {
			const now = get();
			return now && [
				h("div", {class: "attack-parts"}, part(`${signed(now.hit.value)} to hit`, now.hit), part(`${now.dice} ${now.damageType}`, now.damage)),
				!!now.item && h("button", {type: "button", class: "button", onclick: () => showItem(session, now.id)}, "Open the item", icon("open")),
			];
		}});
}

export const describeAttack = ({range, mastery, twoHanded, needsBothHands}) => [range, mastery, needsBothHands && "both hands", twoHanded && `${twoHanded} with two hands`].filter(Boolean).join(" · ");

function drawAttack (session, it, {isMarked = true} = {}) {
	const {id, name, dice, damageType, unit} = it;
	return h("div", {class: "line attack"},
		h("button", {type: "button", class: "line-main", onclick: () => showAttack(session, it)}, h("span", {class: "line-name"}, name, h("small", {class: "use-marks"}, isMarked && useMark(unit), describeAttack(it)))),
		checkButton(session, name, sheet => sheet.attacks.find(other => other.id === id).hit, {roll: () => attack(session, id)}),
		diceButton(session, name, dice, {type: damageType}),
	);
}

export const attacks = {
	title: "Attacks",
	draw: session => session.sheet.attacks.map(it => drawAttack(session, it)),
};

/* ----- By how they are used ----- */

/** Items with charges, such as wands. The items say themselves how they are used. */
export const chargedItems = ({sheet}) => sheet.items.map(item => ({item, uses: sheet.resources.find(it => it.id === item.id)})).filter(it => it.uses);
const drawCharges = (session, {item, uses}) => h("div", {class: "line"},
	h("button", {type: "button", class: "line-main", onclick: () => showItem(session, item.id)}, h("span", {class: "line-name"}, item.name, h("small", {}, "Charges"))),
	drawUses(uses, session),
);

/** Everything a character can turn to in play, apart from attacks and spells. */
export const actives = {
	title: "Active features",
	isShown: session => canBeUsed(session) || !!chargedItems(session).length,
	draw: session => [
		[...Object.keys(TURN), "other"].flatMap(id => featuresFor(session, id)).map(it => drawFeature(it, session, {isTagged: true})),
		!!chargedItems(session).length && h("div", {class: "part"}, h("h3", {}, "Items"), chargedItems(session).map(it => drawCharges(session, it))),
	],
};

/** Attacks are on their own, and the rest isn't a thing to do of its own. */
const LEFT_OUT = /^(attack|cast a spell|don or doff|improvising|other activity|end concentration|opportunity attack)/i;
/** What everyone can do with an action, a bonus action or a reaction, as entries of the books. */
export const standardActions = ({books}, unit) => books.list("action").filter(it => it.source === "PHB" && !LEFT_OUT.test(it.name) && it.time?.some(time => time.unit === unit));

/** The spells that are ready to cast with an action, a bonus action or a reaction: [{spell, source}] */
export const spellsFor = ({sheet}, unit) => sheet.spellcasting.sources.flatMap(source => source.spells.filter(it => it.isPrepared !== false && shortSpell(it.ent).unit === unit).map(spell => ({spell, source})));

function drawTurnPart (session, unit) {
	const armed = session.sheet.attacks.filter(it => it.unit === unit);
	const features = featuresFor(session, unit);
	const spells = spellsFor(session, unit);
	const standard = standardActions(session, unit);
	return [
		!!armed.length && h("div", {class: "part"}, h("h3", {}, "Attacks"), armed.map(it => drawAttack(session, it, {isMarked: false}))),
		!!features.length && h("div", {class: "part"}, h("h3", {}, "Features"), features.map(it => drawFeature(it, session))),
		!!spells.length && h("div", {class: "part"}, h("h3", {}, "Spells"), spells.map(({spell, source}) => drawSpellRow(session, spell, source, {isShort: true}))),
		h("div", {class: "part"}, h("h3", {}, "Everyone can"), h("div", {class: "names"},
			unit === "reaction" && h("button", {type: "button", onclick: () => showEntry("action", session.books.get("action", "opportunity attack|phb"))}, "Opportunity Attack"),
			standard.map(it => h("button", {type: "button", onclick: () => showEntry("action", it)}, it.name)),
		)),
	];
}

const turnCard = unit => ({title: () => useMark(unit), draw: session => drawTurnPart(session, unit)});
export const action = turnCard("action");
export const bonusAction = turnCard("bonus");
export const reaction = turnCard("reaction");
export const others = {
	title: () => useMark("other"),
	isShown: session => !!featuresFor(session, "other").length || !!chargedItems(session).length,
	draw: session => [featuresFor(session, "other").map(it => drawFeature(it, session)), chargedItems(session).map(it => drawCharges(session, it))],
};
