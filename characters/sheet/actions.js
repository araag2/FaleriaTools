import {canBeUsed, drawFeature, featuresFor} from "./features.js";
import {checkButton, diceButton} from "../rolls.js";
import {h, icon} from "../../tools/shared/dom.js";
import {showDetails, showEntry} from "../details.js";
import {TURN} from "../model/round.js";
import {attack, rollDamage} from "./use.js";
import {markButtons, marksOf} from "./weapons.js";
import {drawSpellRow} from "./spells.js";
import {drawUses} from "../uses.js";
import {shortSpell, toText} from "../texts.js";
import {showItem} from "./items.js";
import {partList, signed} from "../view.js";
import {useMark} from "../marks.js";

/** Attacks, and what can be done with an action, a bonus action or a reaction. */

/* ----- Attacks ----- */

/** "slashing or bludgeoning": some weapons let the player choose. */
const typesOf = ({damageType, otherTypes = []}) => [damageType, ...otherTypes].join(" or ");

export function showAttack (session, {id, name}) {
	const part = (title, total) => h("section", {class: "attack-part"}, h("h3", {}, title), partList([...total.parts.map(([from, val]) => [from, signed(val)]), ...total.dice, ...total.modes]));
	const get = () => session.sheet.attacks.find(it => it.id === id);
	showDetails({title: name,
		draw: () => {
			const now = get();
			return now && [
				h("div", {class: "attack-parts"}, part(`${signed(now.hit.value)} to hit`, now.hit), part(`${now.dice} ${typesOf(now)}`, now.damage)),
				!!now.from && h("p", {class: "hint"}, `From ${now.from}`),
				!!now.asBonus && h("p", {}, useMark("bonus"), ` ${now.asBonus}`),
				!!now.entries && toText(now.entries),
				!!now.item && h("div", {class: "buttons item-buttons"},
					markButtons(session, now.item),
					h("button", {type: "button", class: "button", onclick: () => showItem(session, now.id)}, "Open the item", icon("open")),
				),
			];
		}});
}

export const describeAttack = (session, {range, mastery, twoHanded, needsBothHands, times, critical, item, otherTypes}) => [
	times > 1 && `${times} attacks`, range, !!otherTypes?.length && `or ${otherTypes.join(" or ")}`, mastery, needsBothHands && "both hands", twoHanded && `${twoHanded} with two hands`, critical.from < 20 && `critical from ${critical.from}`, ...marksOf(session, item).map(it => it.toLowerCase()),
].filter(Boolean).join(" · ");

/** Those of an action, or that can also be made with a bonus action. */
export const attacksFor = ({sheet}, unit) => sheet.attacks.filter(it => it.unit === unit || (unit === "bonus" && it.asBonus));

export function drawAttack (session, it, {isMarked = true, unit: as = null} = {}) {
	const {id, name, dice, damageType, unit} = it;
	return h("div", {class: "line attack"},
		h("button", {type: "button", class: "line-main", onclick: () => showAttack(session, it)}, h("span", {class: "line-name"}, name, h("small", {class: "use-marks"}, isMarked && useMark(unit), isMarked && !!it.asBonus && useMark("bonus", {isShort: true}), as === "bonus" && it.asBonus ? it.asBonus : describeAttack(session, it)))),
		checkButton(session, name, sheet => sheet.attacks.find(other => other.id === id).hit, {roll: () => attack(session, id, {unit: as})}),
		diceButton(session, name, dice, {type: damageType, roll: () => rollDamage(session, id)}),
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

/** The usual actions that a feature also lets the character do with a bonus action: [feature, entries] */
export const extraBonusActions = ({books, sheet}) => sheet.features.filter(it => it.asBonus && !it.isHidden).map(it => [it, it.asBonus.map(name => books.get("action", `${name}|phb`)).filter(Boolean)]);

/** The spells that are ready to cast with an action, a bonus action or a reaction: [{spell, source}] */
export const spellsFor = ({sheet}, unit) => sheet.spellcasting.sources.flatMap(source => source.spells.filter(it => it.isPrepared !== false && shortSpell(it.ent).unit === unit).map(spell => ({spell, source})));

const drawStandard = it => h("button", {type: "button", onclick: () => showEntry("action", it)}, it.name);

function drawTurnPart (session, unit) {
	const armed = attacksFor(session, unit);
	const features = featuresFor(session, unit);
	const spells = spellsFor(session, unit);
	const standard = standardActions(session, unit);
	return [
		!!armed.length && h("div", {class: "part"}, h("h3", {}, "Attacks"), armed.map(it => drawAttack(session, it, {isMarked: false, unit}))),
		!!features.length && h("div", {class: "part"}, h("h3", {}, "Features"), features.map(it => drawFeature(it, session))),
		!!spells.length && h("div", {class: "part"}, h("h3", {}, "Spells"), spells.map(({spell, source}) => drawSpellRow(session, spell, source, {isShort: true}))),
		h("div", {class: "part"}, h("h3", {}, "Everyone can"), h("div", {class: "names"},
			unit === "reaction" && h("button", {type: "button", onclick: () => showEntry("action", session.books.get("action", "opportunity attack|phb"))}, "Opportunity Attack"),
			standard.map(drawStandard),
		)),
		unit === "bonus" && extraBonusActions(session).map(([{name}, all]) => h("div", {class: "part"}, h("h3", {}, name), h("div", {class: "names"}, all.map(drawStandard)))),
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
