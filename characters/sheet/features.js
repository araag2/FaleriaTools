import {areaField, bonusFields, entriesField, selectField, textField} from "./forms.js";
import {bookName, pageOf, toText} from "../texts.js";
import {describeUses, drawUses} from "./uses.js";
import {foldable, segments} from "../view.js";
import {goBack, showDetails} from "../details.js";
import {h, icon, menuButton, toast} from "../../tools/shared/dom.js";
import {ACTIVATIONS} from "../model/activation.js";
import {RESTS} from "../model/bonuses.js";
import {getOwnRules} from "../model/choices.js";
import {showBrowser} from "./browse.js";
import {useFeature} from "./use.js";
import {useMark} from "../marks.js";

/** The features: in groups that fold, with their text below the name, and everything the player can change about them. */

/** Those to show. One that only lets the player pick something makes way for what was picked. */
export const shownFeatures = ({sheet}, {isWithHidden = false} = {}) => sheet.features.filter(it => !it.isPlain && (isWithHidden || !it.isHidden) && !sheet.features.some(other => other.kind === "optionalfeature" && other.from === it.name));

/** Those that are used with an action and the like. */
export const featuresFor = (session, id) => shownFeatures(session).filter(it => it.activation === id);
export const canBeUsed = session => shownFeatures(session).some(it => it.activation !== "passive");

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
	const {character, sheet} = session;
	const isMarked = isTagged && feature.activation !== "passive";
	const {id, name} = feature;
	const open = session.ui.openFeatures ??= new Set();
	const uses = sheet.resources.find(it => it.id === id);
	const notes = [note, uses && describeUses(uses)].filter(Boolean).join(" · ");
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
		}}, icon("open"), h("span", {class: "line-name"}, name, (notes || isMarked) && h("small", {class: "use-marks"}, isMarked && useMark(feature.activation), notes)));
	const change = fn => changeFeature(session, feature, fn);
	const href = pageOfFeature(feature, session);
	el.append(h("div", {class: "line"},
		button,
		feature.isSwitch && h("input", {"type": "checkbox", "class": "switch", "checked": character.state.on.includes(id), "title": "Turn on or off", "ariaLabel": `${name} is on`, "data-key": `${id}/on`, "onchange": () => useFeature(session, feature)}),
		uses && drawUses(uses, session),
		menuButton(icon("more"), () => [
			["Edit", () => showFeatureForm(session, id)],
			["How it is used", ACTIVATIONS.map(([to, label]) => [label, () => change(it => { it.activation = to; }), {isCurrent: feature.activation === to}])],
			feature.isHidden ? ["Show again", () => change(it => { delete it.isHidden; })] : ["Hide", () => {
				change(it => { it.isHidden = true; });
				toast(`${name} is hidden. You find it at the end of the Features tab.`, ["Undo", () => session.undo()]);
			}],
			!!href && ["Open in FaleriaTools", () => open_(href)],
			feature.kind === "own" && null,
			feature.kind === "own" && ["Delete", () => removeOwn(session, feature), {isDanger: true}],
		], {class: "icon-button", title: "More", ariaLabel: `More for ${name}`}),
	));
	if (open.has(id)) el.append(text());
	return el;
}
const open_ = href => window.open(href, "_blank", "noopener");

function removeOwn (session, {id, name}) {
	session.change(it => { it.own = it.own.filter(own => own.id !== id); });
	toast(`${name} was deleted.`, ["Undo", () => session.undo()]);
}

/* ----- Changing and adding ----- */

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
				isOwn && entriesField(session, "feature/entries", "Text", feature.entries, put("entries")),
				isOwn && bonusFields(session, "feature/bonuses", feature.bonuses, ownIn),
				!isOwn && areaField(session, "feature/note", "Your notes", feature.note, put("note")),
				h("div", {class: "buttons is-wide"},
					!isOwn && session.character.changes[id] && h("button", {type: "button", class: "button", onclick: () => session.change(it => { delete it.changes[id]; })}, "Back to the original"),
					isOwn && h("button", {type: "button", class: "button", onclick: () => { goBack(); removeOwn(session, feature); }}, icon("remove"), "Delete"),
				),
			);
		},
	});
}

function addOwn (session, feature) {
	const id = crypto.randomUUID();
	session.change(it => { it.own.push({id, kind: "own", from: "Your own", entries: [], ...feature}); });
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
