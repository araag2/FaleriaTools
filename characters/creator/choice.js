import {h, icon, iconButton, pAskText, toast} from "../../tools/shared/dom.js";
import {colored, symbol} from "../../tools/shared/symbols.js";
import {ABILITIES, ABILITY_NAMES, sentence, spellLevelName} from "../model/rules.js";
import {bookShort, entriesOf, factsOf, pageOf, schoolOf, shortSpell, toText} from "../texts.js";
import {factList, linkButton, searchInput, segments} from "../view.js";
import {spellMarks} from "../marks.js";

/**
 * Draws any choice (see model/choices.js): chips for names, rows with a text for features, feats and spells, and dropdowns for items.
 * The creator and leveling up only have to say which choices they show.
 */

const FEW = 8; // options that need no search
const MANY_NAMES = 20; // names that are better in a dropdown

export function drawChoice (choice, session, {isUntitled = false} = {}) {
	const {label, count, picked, missing, isOptional, kind} = choice;
	const options = choice.options();
	const isDone = !missing && !isOptional;
	const progress = kind === "way" ? "" : kind === "asi" ? (missing ? "+2 to one, +1 to two, or a feat" : "Chosen") : isOptional ? "Optional" : count > 1 ? `${picked.length} of ${count}` : missing ? "Choose one" : "";
	const body = kind === "item" ? drawItems : ["equipment", "way"].includes(kind) ? drawSets : kind === "asi" ? drawIncrease : options.some(it => it.ent) || kind === "spell" ? drawRows : options.length > MANY_NAMES ? drawNames : drawChips;
	return h("section", {class: `choice ${missing ? "is-open" : ""}`},
		(!isUntitled || !!missing) && h("header", {}, !isUntitled && h("h2", {}, label), h("span", {class: `progress ${isDone ? "is-done" : ""}`}, isDone && !!progress && icon("check"), progress)),
		body(choice, session, options),
	);
}

/** The choices of a step. */
export const drawChoices = (session, step, isLike = () => true) => session.sheet.choices.filter(it => it.step === step && isLike(it)).map(it => drawChoice(it, session));

const canToggle = ({count, picked, canExceed}, value) => picked.includes(value) || count === 1 || picked.length < count || canExceed;

/** Pick an option, or take it back. */
export function toggle (choice, session, value) {
	const {id, count, picked} = choice;
	if (picked.includes(value)) session.pick(id, picked.filter(it => it !== value));
	else if (canToggle(choice, value)) session.pick(id, count === 1 ? [value] : [...picked, value]);
	else toast(`You already have ${count} of ${count}. Take one back first.`);
}

/* ----- Names: skills, languages, abilities ----- */

/** "skill/stealth" is a kind and a name. */
function splitValue (value) {
	const at = value.indexOf("/");
	return at < 0 ? [value in ABILITY_NAMES ? "save" : "", value] : [value.slice(0, at), value.slice(at + 1)];
}
const symbolFor = value => {
	const [kind, name] = splitValue(value);
	return kind === "skill" ? ["skill", name] : kind === "save" ? ["ability", ABILITY_NAMES[name] ?? name] : [kind, name];
};

/** Where else the character has a proficiency from, as picking it twice gives nothing. */
function elsewhere (choice, session, value) {
	if (choice.kind !== "proficiency") return null;
	const [kind, name] = splitValue(value);
	const all = session.sheet.grants.filter(it => it.kind === kind && it.name === name);
	const isPicked = choice.picked.includes(value);
	return all.length > (isPicked ? 1 : 0) ? (all.find(it => it.from !== choice.from) ?? all[0]).from : null;
}

function drawChips (choice, session, options) {
	const {id, picked, count} = choice;
	const isFull = count > 1 && picked.length >= count;
	const added = picked.filter(it => !options.some(option => option.value === it)).map(it => ({value: it, label: sentence(splitValue(it)[1])}));
	const doubles = picked.map(it => [it, elsewhere(choice, session, it)]).filter(([, from]) => from);
	return [
		h("div", {class: "chips"},
			[...options, ...added].map(({value, label}) => {
				const isPicked = picked.includes(value);
				const from = isPicked ? null : elsewhere(choice, session, value);
				const sign = symbol(...symbolFor(value));
				const chip = h("button", {type: "button", class: `chip ${from ? "is-known" : ""} ${isFull && !isPicked ? "is-out" : ""}`, ariaPressed: `${isPicked}`, title: from ? `Already from ${from}` : null, "data-key": `${id}/${value}`, onclick: () => toggle(choice, session, value)}, sign, label);
				return isPicked && sign ? colored(chip, ...symbolFor(value)) : chip;
			}),
			choice.allowsOther && !isFull && otherButton(choice, session),
		),
		doubles.map(([value, from]) => h("p", {class: "warning"}, `${sentence(splitValue(value)[1])} already comes from ${from}. Pick another one.`)),
	];
}

const otherButton = (choice, session) => h("button", {
	type: "button",
	class: "text-button",
	onclick: async () => {
		const name = await pAskText({title: `Another ${choice.allowsOther}`, label: "Name", yes: "Add"});
		if (name) toggle(choice, session, `${choice.allowsOther}/${name.toLowerCase()}`);
	},
}, icon("add"), "Something else");

/** Many names: a dropdown for each. */
function drawNames (choice, session, options) {
	const {picked, count} = choice;
	const names = [...options, ...picked.filter(it => !options.some(option => option.value === it)).map(it => ({value: it, label: sentence(splitValue(it)[1])}))];
	return [
		drawSelects(choice, session, names.map(it => ({...it, note: picked.includes(it.value) ? "" : elsewhere(choice, session, it.value) ? " (you have it)" : ""})), {isOnce: true}),
		choice.allowsOther && picked.length < count && otherButton(choice, session),
	];
}

/* ----- Stats or a feat ----- */

/** +2 to one stat or +1 to two, or a feat. A stat that is picked twice gets +2. */
function drawIncrease (choice, session, options) {
	const {id, picked} = choice;
	const {ui, sheet} = session;
	const key = `${id}/how`;
	const isFeat = picked.some(it => it.includes("|")) || (ui[key] === "feat" && !picked.length);
	const setHow = how => {
		ui[key] = how;
		if (picked.length) session.pick(id, []);
		else session.onChange({isTyping: false});
	};
	const stat = ([ability, name]) => {
		const {score, max} = sheet.abilities[ability];
		const [given, others] = [picked.filter(it => it === ability), picked.filter(it => it !== ability)];
		const button = value => {
			const isOn = given.length === value;
			const isOff = !isOn && (others.length + value > 2 || score - given.length + value > max);
			return h("button", {"type": "button", "ariaPressed": `${isOn}`, "disabled": isOff, "data-key": `${id}/${ability}/${value}`, "onclick": () => session.pick(id, isOn ? others : [...others, ...Array(value).fill(ability)])}, `+${value}`);
		};
		return h("div", {class: "raise"}, colored(h("span", {class: "raise-name"}, symbol("ability", name), name), "ability", name), h("b", {}, score), h("div", {class: "stat-bonus", role: "group", ariaLabel: name}, button(1), button(2)));
	};
	return [
		segments([["stats", "Raise stats"], ["feat", "Take a feat"]], isFeat ? "feat" : "stats", setHow, {key}),
		isFeat ? drawRows(choice, session, options) : h("div", {class: "raises"}, ABILITIES.map(stat)),
	];
}

/* ----- Dropdowns ----- */

function drawSelects ({id, picked, count, label}, session, options, {isOnce = false} = {}) {
	return h("div", {class: "selects"}, Array.from({length: count}, (_, i) => {
		const select = h("select", {"ariaLabel": label, "data-key": `${id}/${i}`, "onchange": () => session.pick(id, [...picked.slice(0, i), select.value, ...picked.slice(i + 1)].filter(Boolean))},
			h("option", {value: ""}, "Choose..."),
			options.filter(it => !isOnce || picked[i] === it.value || !picked.includes(it.value)).map(it => h("option", {value: it.value, selected: picked[i] === it.value}, it.label, it.note ?? "")),
		);
		return select;
	}));
}
const drawItems = (choice, session, options) => options.length ? drawSelects(choice, session, options) : h("p", {class: "hint"}, "Loading the items...");

/** Sets of equipment: "Chain mail" or "Leather armor, a longbow and 20 arrows". */
const drawSets = (choice, session, options) => h("div", {class: "sets"}, options.map(({value, label}) => h("button", {
	type: "button", class: "set", ariaPressed: `${choice.picked.includes(value)}`, onclick: () => { if (!choice.picked.includes(value)) toggle(choice, session, value); },
}, h("span", {class: "mark"}, icon("check")), label)));

/* ----- Rows with a text ----- */

const PAGE_KINDS = {optionalfeature: "optionalfeature", feat: "feat", spell: "spell", subclass: "subclass"};

function drawRows (choice, session, options) {
	const {id, picked, count, kind} = choice;
	if (!options.length) return h("p", {class: "hint"}, session.books.isLoaded(kind === "spell" ? "spell" : "class") ? "There is nothing to choose from yet." : "Loading the spells...");
	const ui = session.ui[id] ??= {search: "", open: new Set(), isBrowsing: false, rows: new Map()};
	ui.choice = choice; // rows are kept, and what is picked changes
	const isLong = options.length > FEW;
	const isListShown = !isLong || picked.length < count || ui.isBrowsing;

	const row = option => {
		const {value, label, note, ent, isUnmet} = option;
		const isPicked = picked.includes(value);
		const isOpen = ui.open.has(value) || (isPicked && count === 1);
		const info = kind === "spell" ? drawSpellInfo(ent) : note ?? (isLong && ent.source ? bookShort(ent.source) : "");
		const main = h("button", {type: "button", class: "option-main", ariaPressed: `${isPicked}`, "data-key": `${id}/${value}`, onclick: () => { ui.isBrowsing &&= !canToggle(ui.choice, value); toggle(ui.choice, session, value); }}, h("span", {class: "mark"}, icon("check")), h("span", {class: "option-name"}, label), h("span", {class: "option-info"}, info));
		const el = h("div", {class: `option-row ${isPicked ? "is-picked" : ""} ${isUnmet ? "is-unmet" : ""}`, "data-name": label.toLowerCase()}, main);
		const text = () => h("div", {class: "option-text"}, factList(factsOf(kind, ent)), toText(entriesOf(ent)), ent.entriesHigherLevel && toText(ent.entriesHigherLevel));
		// A feature that has no page of its own is on the page of its class
		const href = pageOf(PAGE_KINDS[ent.__prop] ?? kind, ent) ?? (ent.className ? pageOf("class", {name: ent.className, source: ent.classSource}) : null);
		el.append(linkButton(href) || "");
		if (isOpen) el.append(text());
		if (!(isPicked && count === 1)) {
			const button = iconButton("down", "Read more", () => {
				const shown = el.querySelector(".option-text");
				if (shown) shown.remove();
				else el.append(text());
				ui.open[shown ? "delete" : "add"](value);
				button.ariaExpanded = `${!shown}`;
			}, {ariaExpanded: `${isOpen}`});
			el.append(button);
		}
		return el;
	};

	/** Lists can be long, so the rows that aren't picked are kept for the next time the page is drawn. */
	const keptRow = option => {
		const key = [option.value, option.isUnmet, option.note].join();
		if (!ui.rows.has(key)) ui.rows.set(key, row(option));
		return ui.rows.get(key);
	};

	const chosen = options.filter(it => picked.includes(it.value));
	if (!isListShown) return h("div", {class: "option-rows"}, chosen.map(row), h("button", {type: "button", class: "text-button", onclick: () => { ui.isBrowsing = true; session.onChange({isTyping: false}); }}, "Change"));
	if (!isLong) return h("div", {class: "option-rows"}, options.map(row));

	// The picked ones stay on top; the others can be searched
	const rest = options.filter(it => !picked.includes(it.value));
	const levels = kind === "spell" ? [...new Set(rest.map(it => it.ent.level))].sort((a, b) => a - b) : [];
	const groups = (levels.length > 1 ? levels.map(level => [spellLevelName(level), rest.filter(it => it.ent.level === level)]) : [["", rest]])
		.map(([title, list]) => h("div", {class: "option-group"}, title && h("h3", {}, title), list.map(keptRow)));
	const none = h("p", {class: "hint", hidden: true}, "Nothing with that name.");
	const filter = txt => {
		ui.search = txt;
		for (const el of groups) {
			for (const it of el.querySelectorAll(".option-row")) it.hidden = !it.dataset.name.includes(txt);
			el.hidden = !el.querySelector(".option-row:not([hidden])");
		}
		none.hidden = groups.some(it => !it.hidden);
	};
	const search = searchInput(kind === "spell" ? "Search spells" : "Search", ui.search, filter, {"data-key": `${id}/search`});
	filter(ui.search);
	return h("div", {class: "option-rows"}, chosen.map(row), search, h("div", {"class": "option-list", "data-scroll": id}, groups, none));
}

function drawSpellInfo (spell) {
	const school = schoolOf(spell);
	return [h("span", {class: "damage-types"}, (spell.damageInflict ?? []).slice(0, 3).map(it => symbol("damage", it))), h("span", {class: "use-marks"}, spellMarks(shortSpell(spell))), colored(h("span", {class: "school"}, symbol("school", school), h("span", {}, sentence(school))), "school", school), h("span", {class: "book"}, bookShort(spell.source))];
}
