import {ABILITIES, ABILITY_NAMES, CONDITIONS, sentence} from "../model/rules.js";
import {addEffect, answer, changeEffect, concentrationOf, effectsOf, endEffect, findEffect, labelOf, takeEffect} from "../model/encounter/effects.js";
import {bubble, h, icon, toast} from "../../tools/shared/dom.js";
import {colorField, paint} from "../looks.js";
import {colored, symbol} from "../../tools/shared/symbols.js";
import {describeRounds, roundsOf} from "../model/lasting.js";
import {fill, glyph, signed} from "../view.js";
import {readHit, rollFor} from "../model/encounter/outcome.js";
import {showCondition, showEntry} from "../details.js";
import {drawStepper} from "../uses.js";
import {logRoll} from "../model/encounter/log.js";
import {saveOf} from "../model/creatures.js";
import {shortSpell} from "../texts.js";

/** Conditions, spells and tags: the chips that show them, the small boxes to put them on and change them, and the saves that they ask for. */

const everyone = ({table: {fighters, reserve}}) => [...fighters, ...reserve];
const nameOf = (session, id) => session.fighter(id)?.name ?? "somebody";
const tell = news => { if (news.length) toast(news.join(" ")); };

/* ----- Chips ----- */

/** All that the chips of a fighter show. */
export const chipsOf = ({encounter}, id) => effectsOf(encounter, id).map(it => ({
	id: it.id,
	kind: it.kind,
	sign: it.name,
	name: labelOf(it),
	color: it.color,
	note: it.note,
	left: it.until?.left ?? null,
	isHeld: it.isConcentration && it.from === id, // it concentrates on it
}));

function drawChip (session, fighterId, {id, kind, sign, name, color, note, left, isHeld}) {
	const title = [isHeld ? `Concentrating on ${name}` : name, left && `${describeRounds(left)} left`, note].filter(Boolean).join(" · ");
	const el = h("button", {"type": "button", "class": `effect is-${kind}`, title, "data-key": `${fighterId}/effect/${id}`, "onclick": evt => openEffect(session, id, fighterId, evt.currentTarget)},
		isHeld ? symbol("use", "concentration") : kind === "condition" ? symbol("condition", sign) : null,
		name,
		!!left && h("small", {}, left),
	);
	if (kind === "tag") return paint(el, color);
	return isHeld ? colored(el, "use", "concentration") : colored(el, "condition", sign);
}
export const drawChips = (session, fighterId, chips) => chips.map(it => drawChip(session, fighterId, it));

/* ----- Saves that they ask for ----- */

export const checksOf = ({encounter}, id) => encounter.checks.filter(it => it.of === id).map(({effect, ...it}) => ({...it, name: labelOf(findEffect(encounter, effect))}));

/** One that the DM says the result of, or that is rolled for a monster. */
function drawCheck (session, {id: fighterId}, {id, ability, dc, name, isConcentration}) {
	const say = isSaved => {
		let news;
		session.change(it => { news = answer(it, session.table, id, isSaved); });
		tell(news);
	};
	const roll = () => {
		const fighter = session.fighter(fighterId);
		const rolled = rollFor({name: `${ABILITY_NAMES[ability]} save, DC ${dc}`, hit: saveOf(fighter, ability), kind: "check"}, {by: fighterId});
		const isSaved = readHit(rolled).total >= dc;
		let news;
		session.change(it => {
			logRoll(it, session.table, {...rolled, name: `${rolled.name}: ${isSaved ? "saved" : "failed"}`, isUse: true});
			news = answer(it, session.table, id, isSaved);
		});
		toast(`${fighter.name} rolled ${readHit(rolled).total}${isSaved ? ": saved" : ": failed"}. ${news.join(" ") || (isConcentration ? `It keeps ${name}.` : `${name} stays.`)}`);
	};
	const button = (key, label, title, onclick) => h("button", {"type": "button", title, "data-key": `${id}/${key}`, onclick}, label);
	return h("span", {class: "effect-check", title: isConcentration ? `To keep concentrating on ${name}` : `To get rid of ${name}`},
		h("span", {}, `DC ${dc} ${ABILITY_NAMES[ability].slice(0, 3)}`, h("small", {}, name)),
		!session.fighter(fighterId)?.hero && button("roll", [glyph("dice-d20"), signed(saveOf(session.fighter(fighterId), ability))], "Roll it", roll),
		button("saved", "Saved", isConcentration ? `It keeps ${name}` : `${name} is over`, () => say(true)),
		button("failed", "Failed", isConcentration ? `${name} ends` : `${name} stays`, () => say(false)),
	);
}
export const drawChecks = (session, fighter, checks) => checks.map(it => drawCheck(session, fighter, it));

/* ----- Putting something on them ----- */

/** What isn't a spell or condition. `until` is "start" or "end" of their own next turn. */
const OTHERS = [
	{name: "Concentrating", isHeld: true},
	{name: "Dodging", until: "start", note: "Attacks against it have disadvantage, and it has advantage on Dexterity saves."},
	{name: "Half cover", note: "+2 to armor class and Dexterity saves"},
	{name: "Hidden"},
	{name: "Raging"},
	{name: "Readied action", until: "start"},
	{name: "Surprised", until: "end", note: "It can't move, act or react until this ends."},
	{name: "Three-quarters cover", note: "+5 to armor class and Dexterity saves"},
];
const COMMON = ["Bane", "Banishment", "Bless", "Faerie Fire", "Haste", "Hex", "Hold Person", "Hunter's Mark", "Invisibility", "Slow"];
/** Longer than a fight, there is nothing to count. */
const MOST_ROUNDS = 100;
const MOST_FOUND = 12;

/** A spell as whoever's turn it is casts it. */
export function effectOfSpell ({table: {current}}, spell, from = current?.of ?? current?.id ?? null) {
	const rounds = roundsOf(spell);
	return {name: spell.name, from, isConcentration: !!from && shortSpell(spell).isConcentration, until: from && rounds && rounds <= MOST_ROUNDS ? {of: from, at: "start", left: rounds} : null};
}
/** One for each spell, although it can be in several books. */
const spellsNamed = (books, test) => [...new Map(books.list("spell").filter(it => test(it.name)).map(it => [it.name, it])).values()];

/** `ids` are those that get it, and `anchor` is what was clicked. */
export function askEffect (session, ids, anchor) {
	const {encounter, books} = session;
	const has = (kind, name) => ids.every(id => encounter.effects.some(it => it.kind === kind && it.name === name && it.on.includes(id)));
	bubble(anchor, close => {
		const change = fn => {
			close();
			session.ui.picked.clear();
			session.change(fn);
		};
		const put = more => change(it => addEffect(it, session.table, {...more, on: ids}));
		const putOther = ({name, isHeld, until, note = ""}) => change(it => {
			for (const id of ids) addEffect(it, session.table, isHeld ? {name: "Concentration", from: id, isConcentration: true} : {name, note, on: [id], until: until ? {of: id, at: until, left: 1} : null});
		});
		const takeAll = (kind, name) => change(it => {
			for (const effect of it.effects.filter(one => one.kind === kind && one.name === name)) for (const id of ids) takeEffect(it, session.table, effect.id, id);
		});
		/** Those that they have already are taken away with a click. */
		const own = (kind, name, more, content) => {
			const isOn = has(kind, name);
			const immune = kind === "condition" ? ids.map(id => session.fighter(id)).filter(it => it.defenses.conditionImmune.some(({types}) => types.includes(name))) : [];
			return h("button", {type: "button", class: `effect is-${kind} ${immune.length ? "is-immune" : ""}`, title: immune.length ? `${[...new Set(immune.map(it => it.base))].join(", ")} can't be ${name}` : null, ariaPressed: `${isOn}`, onclick: () => isOn ? takeAll(kind, name) : put({kind, name, ...more})}, content);
		};
		const other = (label, onclick, mark = null) => h("button", {type: "button", class: "effect is-effect", onclick}, mark, label);

		const list = h("div", {class: "effect-lists"});
		const input = h("input", {type: "search", placeholder: "Condition, spell or your own tag", ariaLabel: "Condition, spell or your own tag", autocomplete: "off", maxLength: 40});
		const group = (title, buttons) => buttons.length > 0 && h("section", {}, h("h4", {}, title), h("div", {class: "effects"}, buttons));
		const draw = () => {
			const typed = input.value.trim();
			const isFound = name => name.toLowerCase().includes(typed.toLowerCase());
			const isUsual = name => typed ? isFound(name) : COMMON.includes(name);
			const tags = new Map(encounter.effects.filter(it => it.kind === "tag" && isFound(it.name)).map(it => [`${it.name}/${it.color}`, it]));
			fill(list,
				group("Conditions", [...CONDITIONS.map(it => [it, {}]), ["exhaustion", {level: 1}]].filter(([it]) => isFound(it)).map(([it, more]) => colored(own("condition", it, more, [symbol("condition", it), sentence(it)]), "condition", it))),
				group(typed ? "Spells" : "Spells: type to find others", spellsNamed(books, isUsual).slice(0, MOST_FOUND).map(it => other(it.name, () => put(effectOfSpell(session, it))))),
				group("Others", OTHERS.filter(it => isFound(it.name)).map(it => other(it.name, () => putOther(it), it.isHeld && symbol("use", "concentration")))),
				group("Your tags", [...tags.values()].map(({name, color}) => paint(own("tag", name, {color}, name), color))),
				!!typed && colorField(`Add “${typed}” as your own tag`, null, color => put({kind: "tag", name: typed, color})),
			);
		};
		input.oninput = draw;
		input.onkeydown = evt => {
			if (evt.key !== "Enter") return;
			evt.preventDefault();
			// The first that was found, or else a tag
			if (input.value.trim()) list.querySelector(".effect, .swatch:not(.is-usual)")?.click();
		};
		draw();
		return [ids.length > 1 && h("strong", {}, `${ids.length} creatures`), h("div", {class: "search"}, icon("search"), input), list];
	}, {class: "effect-box"});
}

/* ----- Changing one ----- */

const DURATIONS = [[null, "Until you end it"], [1, "1 round"], [2, "2 rounds"], [3, "3 rounds"], [5, "5 rounds"], [10, "1 minute"], [100, "10 minutes"]];

function openEffect (session, id, fighterId, anchor) {
	bubble(anchor, (close, again) => {
		const {encounter} = session;
		const it = findEffect(encounter, id);
		if (!it) return [];
		const change = (more, key = null) => session.change(file => changeEffect(file, session.table, id, more), {key});
		/** What changes which fields there are. */
		const set = more => { change(more); again(); };
		const finish = fn => {
			let news;
			close();
			session.change(file => { news = fn(file) ?? []; });
			tell(news);
		};
		const select = (label, options, value, pick) => {
			const el = h("select", {ariaLabel: label, onchange: () => pick(options[el.selectedIndex][0])}, options.map(([one, name]) => h("option", {selected: one === value}, name)));
			return el;
		};
		const line = (label, ...content) => h("div", {class: "effect-line"}, h("span", {class: "label"}, label), h("div", {}, content));
		const fighters = everyone(session).map(one => [one.id, one.name]);
		const {until, save} = it;
		const lasts = until && !DURATIONS.some(([left]) => left === until.left) ? [...DURATIONS, [until.left, describeRounds(until.left)]].sort(([a], [b]) => (a ?? 0) - (b ?? 0)) : DURATIONS;
		const spell = it.kind === "effect" && spellsNamed(session.books, name => name === it.name)[0];
		const read = it.kind === "condition" ? () => showCondition(it.name) : spell ? () => showEntry("spell", spell) : null;
		const toggle = one => set({on: it.on.includes(one) ? it.on.filter(other => other !== one) : [...it.on, one]});
		const isHeld = concentrationOf(encounter, fighterId) === it;

		return [
			h("header", {},
				it.kind === "condition"
					? colored(h("strong", {class: "effect-title"}, symbol("condition", it.name), sentence(it.name)), "condition", it.name)
					: h("input", {type: "text", class: "effect-title", value: it.name, ariaLabel: "Name", maxLength: 40, oninput: evt => { if (evt.target.value.trim()) change({name: evt.target.value.trim()}, `effect/${id}/name`); }}),
				!!read && h("button", {type: "button", class: "text-button", onclick: read}, "Read it"),
			),
			!!it.level && line("Level", drawStepper({value: it.level, key: "effect/level", less: it.level > 1 ? () => set({level: it.level - 1}) : null, more: it.level < 6 ? () => set({level: it.level + 1}) : null})),
			it.kind === "tag" && colorField("", it.color, color => set({color})),
			it.kind !== "tag" && [
				line("Lasts", select("How long it lasts", lasts, until?.left ?? null, left => set({until: left && {of: until?.of ?? it.from ?? fighterId, at: until?.at ?? "end", left}}))),
				!!until && line("Until the", select("Start or end of the turn", [["start", "start"], ["end", "end"]], until.at, at => set({until: {...until, at}})), h("span", {}, "of"), select("Whose turn", fighters, until.of, of => set({until: {...until, of}}))),
				line("Concentration", select("Who concentrates on it", [[null, "Nobody"], ...fighters], it.isConcentration ? it.from : null, from => set({from: from ?? it.from, isConcentration: !!from}))),
				line("Save each turn", select("Which save ends it", [[null, "None"], ...ABILITIES], save?.ability ?? null, ability => set({save: ability && {ability, dc: save?.dc ?? 13}})), !!save && h("input", {type: "text", class: "is-number", inputMode: "numeric", value: save.dc, ariaLabel: "DC", title: "DC", oninput: evt => { if (/^\d{1,2}$/.test(evt.target.value.trim())) change({save: {...save, dc: Number(evt.target.value)}}, `effect/${id}/dc`); }})),
			],
			h("input", {type: "text", placeholder: "Your note", ariaLabel: "Note", value: it.note, maxLength: 200, oninput: evt => change({note: evt.target.value}, `effect/${id}/note`)}),
			h("div", {class: "effect-on"}, h("span", {class: "label"}, "On"), h("div", {class: "effects"}, fighters.map(([one, name]) => h("button", {type: "button", class: "effect is-who", ariaPressed: `${it.on.includes(one)}`, onclick: () => toggle(one)}, name)))),
			h("div", {class: "buttons"},
				(it.on.length > 1 || (isHeld && it.on.length > 0)) && it.on.includes(fighterId) && h("button", {type: "button", class: "button", onclick: () => finish(file => takeEffect(file, session.table, id, fighterId))}, `Not on ${nameOf(session, fighterId)}`),
				h("button", {type: "button", class: "button danger", onclick: () => finish(file => endEffect(file, session.table, id))}, it.kind === "tag" ? "Remove" : it.on.length > 1 ? "End it for all" : "End it"),
			),
		];
	}, {class: "effect-box is-one"});
}

/** The button to put something on a fighter. */
export const effectButton = (session, id, content, props = {}) => h("button", {"type": "button", "title": "Condition, spell or tag", "ariaLabel": "Condition, spell or tag", "data-key": `${id}/add-effect`, "onclick": evt => askEffect(session, [id], evt.currentTarget), ...props}, content);
