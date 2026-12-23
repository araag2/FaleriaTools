import {areaField, bonusFields, entriesField, selectField, textField} from "./forms.js";
import {bookName, pageOf, toText} from "../texts.js";
import {lookFields, ownGlyph, paint} from "../looks.js";
import {describeUses, drawUses} from "../uses.js";
import {foldable, segments} from "../view.js";
import {goBack, showDetails} from "../details.js";
import {h, icon, menuButton, pAsk, toast} from "../../tools/shared/dom.js";
import {ACTIVATIONS} from "../model/activation.js";
import {RESTS} from "../model/bonuses.js";
import {getOwnRules} from "../model/choices.js";
import {showBrowser} from "../browse.js";
import {canUse, heal, leaveForm, leftOf, slotsFor, spend} from "../model/play.js";
import {pAskAmount} from "../hit-points.js";
import {describeCost, describeDice, isFixed, isRolledLater, rollFeature, use, useFeature} from "./use.js";
import {writeDice} from "../model/dice.js";
import {diceButton, rollAmount} from "../rolls.js";
import {markPicker} from "./weapons.js";
import {showConversion, showRecovery} from "./recover.js";
import {showForms} from "./summons.js";
import {useMark} from "../marks.js";

/** The features: in groups that fold, with their text below the name, and everything the player can change about them. */

/** Those to show. One that only lets the player pick something makes way for what was picked. */
export const shownFeatures = ({sheet}, {isWithHidden = false} = {}) => sheet.features.filter(it => !it.isPlain && (isWithHidden || !it.isHidden) && !sheet.features.some(other => other.kind === "optionalfeature" && other.from === it.name));

/** Those that are used with an action and the like. */
export const featuresFor = (session, id) => shownFeatures(session).filter(it => it.activation === id);
export const canBeUsed = session => shownFeatures(session).some(it => it.activation !== "passive");

/** Start to use a feature. For some, the player first picks what to get. */
export function startFeature (session, feature) {
	if (feature.isSwitch && session.character.state.on.includes(feature.id)) useFeature(session, feature);
	else if (feature.becomes) showForms(session, feature);
	else if (feature.recovers) showRecovery(session, feature);
	else if (feature.gives === "slots") showConversion(session, feature);
	else if (feature.asks === "dice") pRollSome(session, feature);
	else if (feature.asks) pHeal(session, feature);
	else if (feature.spends?.most) pSpendSome(session, feature);
	else if (feature.spends?.slot) pSpendSlot(session, feature);
	else useFeature(session, feature);
}
/** Spend some of a pool of hit points, such as Lay on Hands. */
async function pHeal (session, feature) {
	const left = leftOf(session.character, session.sheet, feature.id);
	const [who, amount] = await pAskAmount(`${feature.name}, ${left} left`, TARGETS) ?? [];
	if (!who) return;
	const spent = Math.min(left, Math.abs(amount));
	use(session, {unit: feature.activation, name: feature.name, note: `${spent} hit points`}, it => {
		spend(it, session.sheet, feature.id, spent);
		if (who === "self") heal(it, session.sheet, spent);
	});
	toast(`${feature.name}: ${spent} hit points${who === "self" ? " back" : ""}.`, ["Undo", () => session.undo()]);
}
const TARGETS = [["self", "Heal yourself", "heal"], ["other", "Heal someone else"]];
/** Roll some of a pool of dice, such as Healing Light. */
async function pRollSome (session, feature) {
	const {id, name, activation} = feature;
	const {die, most} = session.sheet.resources.find(it => it.id === id);
	const left = Math.min(most, leftOf(session.character, session.sheet, id));
	const [who, amount] = await pAskAmount(`${name}: 1 to ${left} dice`, TARGETS) ?? [];
	if (!who) return;
	const count = Math.max(1, Math.min(left, Math.abs(amount)));
	const dice = `${count}${die.replace(/^1/, "")}`;
	use(session, {unit: activation, name, note: dice}, it => spend(it, session.sheet, id, count));
	rollAmount(session, name, dice, {actions: who === "self" ? [["Heal yourself", total => session.change(it => heal(it, session.sheet, total))]] : []});
}
/** Something that costs as much as the player wants, such as a Twinned Spell. */
async function pSpendSome (session, feature) {
	const {spends} = feature;
	const most = Math.min(spends.most, leftOf(session.character, session.sheet, spends.id));
	const [how, amount] = await pAskAmount(`${feature.name}: 1 to ${most} points`, [["spend", "Spend"]]) ?? [];
	if (how) useWith(session, feature, Math.max(spends.amount, Math.min(most, amount)), it => ({amount: it}));
}
/** Something that takes a spell slot, such as Combat Wild Shape: of which level? */
async function pSpendSlot (session, feature) {
	const slots = slotsFor(session.character, session.sheet, feature.spends);
	const picked = slots.length > 1 && feature.dice?.isPerCost
		? await pAsk({title: feature.name, text: "Which spell slot?", class: "is-list", buttons: [...slots.map(({level, left, cost}) => [`${level}`, `Level ${level} · ${cost ? `${cost} points` : `${left} left`}`]), ["", "Cancel"]]})
		: slots[0].level;
	if (picked) useWith(session, feature, Number(picked), it => ({slot: it, isExact: true}));
}
/** The more is spent, the more dice some have. */
const useWith = (session, feature, amount, costOf) => useFeature(session, {...feature, spends: {...feature.spends, ...costOf(amount)}, ...feature.dice?.isPerCost && {dice: {...feature.dice, dice: writeDice(feature.dice, amount)}}});

/** What there is to say about using it: what it costs, how much is left, and its dice. */
export function usingNotes ({character, sheet}, feature) {
	const {spends, renews} = feature;
	return [describeDice(feature), spends && (spends.slot ? describeCost(spends) : `${describeCost(spends)}, ${leftOf(character, sheet, spends.id)} left`), renews && `after that, ${describeCost(renews)}`];
}
/** The dice of something that is on, to roll as often as they are needed. Those on top of a hit are offered there. */
export const drawDice = (session, feature) => {
	const {id, name, dice} = feature;
	if (!dice || dice.is === "extra" || !isRolledLater(feature) || !session.character.state.on.includes(id)) return null;
	return diceButton(session, name, dice.dice, {type: dice.type, isHealing: dice.is === "healing", roll: () => rollFeature(session, feature)});
};
/** The button of a feature: it turns on or off, is used, or only rolls its dice. Null if there is nothing to do with it. */
function useButton (session, feature) {
	const {character, sheet} = session;
	const {id, name, isSwitch, dice, spends, renews, uses, recovers, becomes, gives, asks} = feature;
	const isOn = character.state.on.includes(id);
	const isReady = canUse(character, sheet, feature);
	if (isSwitch) return h("input", {"type": "checkbox", "class": "switch", "checked": isOn, "disabled": !isOn && !isReady, "title": isOn || isReady ? "Turn on or off" : "Nothing left to use it", "ariaLabel": `${name} is on`, "data-key": `${id}/on`, "onchange": () => startFeature(session, feature)});
	const button = (label, onclick) => h("button", {"type": "button", "class": "wear is-use", "disabled": !onclick, "data-key": `${id}/use`, onclick}, label);
	if (becomes && sheet.form) return button("Leave the form", () => use(session, {unit: "bonus", name, note: "ends"}, leaveForm));
	if (spends || renews || recovers || becomes || gives || asks || (dice && uses) || isFixed(feature)) return button("Use", isReady ? () => startFeature(session, feature) : null);
	return dice && /d/.test(dice.dice) ? diceButton(session, name, dice.dice, {type: dice.type, isHealing: dice.is === "healing", roll: () => rollFeature(session, feature)}) : null;
}

/** The page of the site that has a feature: its own, or that of its class, mortal type or background. */
function pageOfFeature (feature, {sheet}) {
	const cls = sheet.classes.find(it => feature.classId?.startsWith(it.id));
	switch (feature.kind) {
		case "class": return cls && pageOf("class", cls.ent, {subclass: feature.classId === cls.id ? null : cls.subclass});
		case "race": return pageOf("race", sheet.race);
		case "background": return pageOf("background", sheet.background);
		case "aspiration": return pageOf("aspiration", sheet.aspiration?.ent);
		default: return pageOf(feature.page ?? feature.kind, {name: feature.name, source: feature.book});
	}
}

/** Change something about a feature: the player's own ones directly, and the others next to the original. */
const changeFeature = (session, {id, kind}, fn) => session.change(character => {
	const own = kind === "own" ? character.own.find(it => it.id === id) : null;
	const changes = own ?? (character.changes[id] ??= {});
	fn(changes);
	if (!own && !Object.keys(changes).length) delete character.changes[id];
});

const originOf = ({from, level, book}) => [from, level && `level ${level}`, book && bookName(book)].filter(Boolean).join(" · ");

/** A feature: its name, which unfolds the text, and its uses. `isTagged` shows how it is used. */
export function drawFeature (feature, session, {isTagged = false, note = ""} = {}) {
	const {sheet} = session;
	const isMarked = isTagged && feature.activation !== "passive";
	const {id, name} = feature;
	const open = session.ui.openFeatures ??= new Set();
	const uses = sheet.resources.find(it => it.id === id);
	const notes = [note, ...usingNotes(session, feature), uses && describeUses(uses)].filter(Boolean).join(" · ");
	const el = h("div", {class: "feature"});
	const text = () => h("div", {class: "feature-text"}, toText(feature.entries), feature.note && h("p", {class: "own-note"}, feature.note), h("p", {class: "hint"}, originOf(feature)));
	const button = h("button", {"type": "button",
		"class": "line-main",
		"ariaExpanded": `${open.has(id)}`,
		"data-key": `feature/${id}`,
		"onclick": () => {
			const shown = el.querySelector(".feature-text");
			if (shown) shown.remove();
			else el.append(text());
			open[shown ? "delete" : "add"](id);
			button.ariaExpanded = `${!shown}`;
		}}, icon("open"), ownGlyph(feature.sign), h("span", {class: "line-name"}, name, (notes || isMarked) && h("small", {class: "use-marks"}, isMarked && useMark(feature.activation), notes)));
	if (feature.color) paint(button, feature.color);
	const change = fn => changeFeature(session, feature, fn);
	const href = pageOfFeature(feature, session);
	el.append(h("div", {class: "line"},
		button,
		uses && drawUses(uses, session),
		drawDice(session, feature),
		useButton(session, feature),
		menuButton(icon("more"), () => [
			["Edit", () => showFeatureForm(session, id)],
			["Duplicate", () => {
				showFeatureForm(session, duplicate(session, feature));
				toast(`${name} was duplicated.`, ["Undo", () => session.undo()]);
			}],
			["How it is used", ACTIVATIONS.map(([to, label]) => [label, () => change(it => { it.activation = to; }), {isCurrent: feature.activation === to}])],
			feature.isHidden ? ["Show again", () => change(it => { delete it.isHidden; })] : ["Hide", () => {
				change(it => { it.isHidden = true; });
				toast(`${name} is hidden. You find it at the end of the Features tab.`, ["Undo", () => session.undo()]);
			}],
			!!href && ["Open in FaleriaTools", () => open_(href)],
			...feature.kind === "own" ? [null] : [],
			feature.kind === "own" && ["Delete", () => removeOwn(session, feature), {isDanger: true}],
		], {class: "icon-button", title: "More", ariaLabel: `More for ${name}`}),
	));
	el.append(markPicker(session, feature) ?? "");
	if (open.has(id)) el.append(text());
	return el;
}
const open_ = href => window.open(href, "_blank", "noopener");

function removeOwn (session, {id, name}) {
	session.change(it => { it.own = it.own.filter(own => own.id !== id); });
	toast(`${name} was deleted.`, ["Undo", () => session.undo()]);
}

/* ----- Changing and adding ----- */

/** What a copy of a feature of the books has from it: what it does when it is used. What it always gives counts only once, so that a copy changes no number. */
const COPIED = ["book", "entries", "activation", "sign", "color", "note", "classId", "uses", "roll", "cost", "isSwitch", "lasts", "group", "filter", "asks", "asBonus"];
function duplicate (session, {id, name, bonuses, ...feature}) {
	const own = session.character.own.find(it => it.id === id);
	if (own) return addOwn(session, {...structuredClone(own), name: `${name} (copy)`, page: null});
	const onlyOn = bonuses?.filter(it => [it.when].flat().includes("on")) ?? [];
	const copied = Object.fromEntries(COPIED.filter(key => feature[key] !== undefined).map(key => [key, structuredClone(feature[key])]));
	return addOwn(session, {...copied, name: `${name} (copy)`, ...onlyOn.length && {bonuses: structuredClone(onlyOn)}});
}

export function showFeatureForm (session, id) {
	const find = () => session.sheet.features.find(it => it.id === id);
	const ownIn = character => character.own.find(it => it.id === id);
	const {kind} = find();
	const isOwn = kind === "own";
	const set = fn => (character, val) => {
		const target = isOwn ? ownIn(character) : character.changes[id] ??= {};
		fn(target, val);
		if (!isOwn && !Object.keys(target).length) delete character.changes[id];
	};
	const put = key => set((target, val) => { if (val) target[key] = val; else delete target[key]; });
	/** Without a number, it has no uses; a feature of the books then loses those it came with. */
	const setUses = key => set((target, val) => {
		const {max, per} = {per: "long", ...find()?.uses, [key]: val};
		target.uses = `${max ?? ""}`.trim() ? {...find()?.uses, max: `${max}`.trim(), per} : null;
	});
	showDetails({
		title: () => find()?.name ?? "",
		subtitle: isOwn ? "Your own" : "Your changes",
		draw: () => {
			const feature = find();
			return feature && h("div", {class: "fields"},
				textField(session, "feature/name", "Name", feature.name, put("name")),
				selectField(session, "feature/activation", "How it is used", ACTIVATIONS, feature.activation, put("activation")),
				textField(session, "feature/max", "Can be used", `${feature.uses?.max ?? ""}`, setUses("max"), {placeholder: "Any number of times", title: "A number, or a formula with level, prof and str, dex, con, int, wis or cha"}),
				selectField(session, "feature/per", "Comes back after", RESTS, feature.uses?.per ?? "long", setUses("per")),
				entriesField(session, "feature/entries", "Text", feature.entries, put("entries")),
				isOwn ? bonusFields(session, "feature/bonuses", feature.bonuses, ownIn) : bonusFields(session, "feature/bonuses", session.character.changes[id]?.bonuses, it => it.changes[id] ??= {}, "More bonuses"),
				!isOwn && areaField(session, "feature/note", "Your notes", feature.note, put("note")),
				lookFields(session, feature, (key, val) => session.change(it => put(key)(it, val))),
				h("div", {class: "buttons is-wide"},
					!isOwn && Object.keys(session.character.changes[id] ?? {}).length > 0 && h("button", {type: "button", class: "button", onclick: () => session.change(it => { delete it.changes[id]; })}, "Back to the original"),
					isOwn && h("button", {type: "button", class: "button", onclick: () => { goBack(); removeOwn(session, feature); }}, icon("remove"), "Delete"),
				),
			);
		},
	});
}

function addOwn (session, feature) {
	const id = crypto.randomUUID();
	session.change(it => { it.own.push({kind: "own", from: "Your own", entries: [], ...feature, id}); });
	return id;
}

const showFeats = session => showBrowser({
	title: "Add a feature",
	kind: "feat",
	getList: opts => ["feat", "optionalfeature"].flatMap(it => session.books.list(it, opts)).sort((a, b) => a.name.localeCompare(b.name)),
	filters: [["Feats", it => it.__prop !== "optionalfeature"], ["Fighting styles, invocations and the like", it => it.__prop === "optionalfeature"]],
	add: ent => {
		const {bonuses, uses, unarmed, weapons} = getOwnRules(ent) ?? {};
		addOwn(session, {name: ent.name, book: ent.source, page: ent.__prop === "optionalfeature" ? "optionalfeature" : "feat", entries: structuredClone(ent.entries ?? []), ...structuredClone({bonuses, uses, unarmed, weapons})});
	},
});

/** A feature made by the player, or one from the books that a table gives. */
export const addFeatureButton = session => menuButton([icon("add"), "Add"], () => [
	["From the books...", () => showFeats(session)],
	["Make your own", () => showFeatureForm(session, addOwn(session, {name: "New feature", activation: "passive"}))],
], {class: "text-button"});

/* ----- The cards ----- */

const FILTERS = [["all", "All"], ["active", "Active"], ["passive", "Passive"]];
/** The kinds of features, in the order they are shown. */
const KINDS = [["class", "optionalfeature"], ["race"], ["background"], ["feat"], ["aspiration"], ["own"]];

/** A group that folds, and stays that way. */
export const drawGroup = (session, id, title, count, draw, {isOpen = true} = {}) => foldable(title, {
	"class": "foldable group",
	"note": `${count}`,
	"isOpen": session.character.view.folded?.[id] === undefined ? isOpen : !session.character.view.folded[id],
	draw,
	"onToggle": isNow => session.look(view => { (view.folded ??= {})[id] = !isNow; }),
});

export const featureList = {
	title: "Features",
	drawActions: session => [segments(FILTERS, session.character.view.features ?? "all", id => session.look(view => { view.features = id; })), addFeatureButton(session)],
	draw: session => {
		const {sheet} = session;
		const which = session.character.view.features ?? "all";
		const all = shownFeatures(session, {isWithHidden: true});
		const isWanted = it => which === "all" || (which === "passive") === (it.activation === "passive");
		const groupOf = it => it.kind === "feat" ? "Feats" : it.kind === "optionalfeature" ? sheet.classes.find(({id}) => it.classId?.startsWith(id))?.ent.name ?? it.from : it.from;
		const rows = KINDS.flatMap(kinds => all.filter(it => kinds.includes(it.kind) && !it.isHidden && isWanted(it)));
		const hidden = all.filter(it => it.isHidden);
		const noteOf = it => it.kind === "optionalfeature" ? it.from : it.level > 1 ? `Level ${it.level}` : "";
		const drawRows = list => () => list.map(it => drawFeature(it, session, {isTagged: true, note: noteOf(it)}));
		return [
			!rows.length && h("p", {class: "hint"}, "Nothing here."),
			[...new Set(rows.map(groupOf))].map(group => {
				const list = rows.filter(it => groupOf(it) === group);
				return drawGroup(session, `features/${group}`, group, list.length, drawRows(list));
			}),
			!!hidden.length && drawGroup(session, "features/hidden", "Hidden", hidden.length, drawRows(hidden), {isOpen: false}),
		];
	},
};

/** What the character has all the time, without its text. */
export const passives = {
	title: "Passive features",
	isShown: session => shownFeatures(session).some(it => it.activation === "passive"),
	draw: session => shownFeatures(session).filter(it => it.activation === "passive").map(it => drawFeature(it, session, {note: it.book ? "" : it.from})),
};
