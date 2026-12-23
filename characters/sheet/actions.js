import {checkButton, diceButton, rollAmount} from "../rolls.js";
import {drawFeature, shownFeatures} from "./features.js";
import {h, icon} from "../../tools/shared/dom.js";
import {showDetails, showEntry} from "../details.js";
import {drawSpellRow} from "./spells.js";
import {drawUses} from "./uses.js";
import {shortSpell} from "../texts.js";
import {showItem} from "./items.js";
import {signed} from "../view.js";

/** Attacks, and what can be done with an action, a bonus action or a reaction. */

/* ----- Attacks ----- */

function showAttack (session, attack) {
	const part = (title, total) => h("section", {class: "attack-part"}, h("h3", {}, title), h("ul", {class: "number-parts"}, total.parts.map(([from, val]) => h("li", {}, h("span", {}, from), h("b", {}, signed(val))))));
	const get = () => session.sheet.attacks.find(it => it.id === attack.id);
	showDetails({title: attack.name,
		draw: () => {
			const now = get();
			return now && [
				h("div", {class: "attack-parts"}, part(`${signed(now.hit.value)} to hit`, now.hit), part(`${now.dice} ${now.damageType}`, now.damage)),
				!!now.item && h("button", {type: "button", class: "button", onclick: () => showItem(session, now.id)}, "Open the item", icon("open")),
			];
		}});
}

function drawAttack (session, attack) {
	const {id, name, dice, damageType, twoHanded, range, mastery} = attack;
	const next = {label: "damage", fn: isCritical => rollAmount(name, dice, {type: damageType, isCritical})};
	return h("div", {class: "line attack"},
		h("button", {type: "button", class: "line-main", onclick: () => showAttack(session, attack)}, h("span", {class: "line-name"}, name, h("small", {}, [range, mastery, twoHanded && `${twoHanded} with two hands`].filter(Boolean).join(" · ")))),
		checkButton(session, name, sheet => sheet.attacks.find(it => it.id === id).hit, {next}),
		diceButton(session, name, dice, {type: damageType}),
	);
}

export const attacks = {
	title: "Attacks",
	draw: session => session.sheet.attacks.map(it => drawAttack(session, it)),
};

/* ----- By how they are used ----- */

const TITLES = {action: "Actions", bonus: "Bonus actions", reaction: "Reactions", other: "Other"};
const featuresFor = (session, id) => shownFeatures(session).filter(it => it.activation === id);
/** Items with charges, such as wands. The items say themselves how they are used. */
const chargedItems = ({sheet}) => sheet.items.map(item => ({item, uses: sheet.resources.find(it => it.id === item.id)})).filter(it => it.uses);
const drawCharges = (session, {item, uses}) => h("div", {class: "line"},
	h("button", {type: "button", class: "line-main", onclick: () => showItem(session, item.id)}, h("span", {class: "line-name"}, item.name, h("small", {}, "Charges"))),
	drawUses(uses, session),
);

/** Everything a character can turn to in play, apart from attacks and spells. */
export const actives = {
	title: "Active features",
	isShown: session => shownFeatures(session).some(it => it.activation !== "passive") || !!chargedItems(session).length,
	draw: session => [
		Object.keys(TITLES).map(id => [id, featuresFor(session, id)]).filter(([, list]) => list.length).map(([id, list]) => h("div", {class: "part"}, h("h3", {class: `is-${id}`}, TITLES[id]), list.map(it => drawFeature(it, session)))),
		!!chargedItems(session).length && h("div", {class: "part"}, h("h3", {}, "Items"), chargedItems(session).map(it => drawCharges(session, it))),
	],
};

/** Attacks are on their own card, and the usual ways to spend an action are named below. */
const LEFT_OUT = /^(attack|cast a spell|don or doff|improvising|other activity|end concentration)/i;
function drawStandard ({books}, id) {
	const all = books.list("action").filter(it => it.source === "PHB" && !LEFT_OUT.test(it.name) && it.time?.some(time => time.unit === id));
	return !!all.length && h("div", {class: "part"}, h("h3", {}, "Everyone can"), h("div", {class: "names"}, all.map(it => h("button", {type: "button", onclick: () => showEntry("action", it)}, it.name))));
}

function drawTurnPart (session, id) {
	const {sources} = session.sheet.spellcasting;
	const spells = sources.flatMap(source => source.spells.filter(it => it.isPrepared !== false && shortSpell(it.ent).unit === id).map(spell => ({spell, source})));
	const features = featuresFor(session, id);
	return [
		id === "action" && h("div", {class: "part"}, h("h3", {}, "Attacks"), attacks.draw(session)),
		!!features.length && h("div", {class: "part"}, h("h3", {}, "Features"), features.map(it => drawFeature(it, session))),
		!!spells.length && h("div", {class: "part"}, h("h3", {}, "Spells"), spells.map(({spell, source}) => drawSpellRow(session, spell, source, {isShort: true}))),
		drawStandard(session, id),
	];
}

const turnCard = id => ({title: {action: "Action", bonus: "Bonus action", reaction: "Reaction"}[id], draw: session => drawTurnPart(session, id)});
export const action = turnCard("action");
export const bonusAction = turnCard("bonus");
export const reaction = turnCard("reaction");
export const others = {
	title: "Without an action",
	isShown: session => !!featuresFor(session, "other").length || !!chargedItems(session).length,
	draw: session => [featuresFor(session, "other").map(it => drawFeature(it, session)), chargedItems(session).map(it => drawCharges(session, it))],
};
