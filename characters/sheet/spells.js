import {bookShort, schoolOf, shortSpell, spellLevelName} from "../texts.js";
import {castSpell, getUsableSlots, setSlots} from "../model/play.js";
import {checkButton, diceButton, rollAmount} from "../rolls.js";
import {colored, symbol} from "../../tools/shared/symbols.js";
import {drawChoice, spellMarks, toggle} from "../creator/choice.js";
import {goBack, showDetails, showEntry, showNumber} from "../details.js";
import {h, icon, menuButton, toast} from "../../tools/shared/dom.js";
import {ABILITY_NAMES} from "../model/rules.js";
import {drawPips} from "./uses.js";
import {readSpellDice} from "../model/spellcasting.js";
import {refOf} from "../model/character.js";
import {showBrowser} from "./browse.js";

/** Spells and spell slots. */

const PACT = "pact";

/* ----- Casting ----- */

/** The ways to cast a spell now: [{label, how}], where `how` is what play.js needs. One in a spellbook that isn't prepared can only be a ritual. */
function waysToCast ({character, sheet}, {ent, level, use, isPrepared}) {
	const {isRitual} = shortSpell(ent);
	const asRitual = {label: "As a ritual, without a slot", how: {}};
	if (isPrepared === false) return isRitual ? [asRitual] : [];
	if (!level || use?.will) return [{label: level ? "At will" : "Cast", how: {}}];
	const left = use?.id ? use.max - (character.state.uses[use.id] ?? 0) : 0;
	return [
		left > 0 && {label: `Without a slot (${left} left)`, how: {use}},
		...getUsableSlots(character, sheet.spellcasting, level).map(slot => ({label: `${slot.isPact ? "Pact slot, " : ""}${spellLevelName(slot.level)} (${slot.left} left)`, how: {slot}})),
		isRitual && asRitual,
	].filter(Boolean);
}

function cast (session, {ent}, {slot, use}) {
	const before = session.character.state.concentration;
	const {isConcentration} = shortSpell(ent);
	session.change(it => castSpell(it, ent, {slot, use}));
	const spent = slot ? `${slot.isPact ? "Pact" : spellLevelName(slot.level)} slot spent.` : "";
	const ended = isConcentration && before && before !== ent.name ? `Concentration on ${before} ends.` : "";
	toast([`You cast ${ent.name}.`, spent, ended].filter(Boolean).join(" "), ["Undo", () => session.undo()]);
}

function castButton (session, spell) {
	if (!spell.level && !shortSpell(spell.ent).isConcentration) return null; // nothing to keep track of
	const ways = waysToCast(session, spell);
	const props = {"class": "button cast-button", "data-key": `cast/${spell.ent.name}`};
	if (ways.length > 1) return menuButton(["Cast", icon("down")], () => ways.map(it => [it.label, () => cast(session, spell, it.how)]), props);
	return h("button", {type: "button", disabled: !ways.length, title: ways.length ? ways[0].label : "No slots left", onclick: () => cast(session, spell, ways[0].how), ...props}, spell.isPrepared === false ? "Ritual" : "Cast");
}

/* ----- A spell ----- */

/** `isShort` leaves out what the place already says. `prepared` is the choice of the spells to prepare from a spellbook. */
export function drawSpellRow (session, spell, source, {isShort = false, prepared = null} = {}) {
	const {ent, use, mode} = spell;
	const {sheet} = session;
	const short = shortSpell(ent);
	const [save] = ent.savingThrow ?? [];
	const dice = readSpellDice(ent, sheet.level, sheet.abilities[source.ability].mod);
	const isReady = spell.isPrepared !== false;
	const abilityId = Object.keys(ABILITY_NAMES).find(id => ABILITY_NAMES[id].toLowerCase() === save);
	const next = dice && !dice.isHealing ? {label: "damage", fn: isCritical => rollAmount(ent.name, dice.dice, {type: dice.type, isCritical})} : null;
	const open = () => showEntry("spell", ent, {before: mode === "added" && h("button", {type: "button",
		class: "button",
		onclick: () => {
			goBack();
			session.change(it => { it.spells = it.spells.filter(own => own.ref.toLowerCase() !== spell.ref.toLowerCase()); });
		}}, icon("remove"), "Remove this spell")});
	return h("div", {class: `line spell ${isReady ? "" : "is-unprepared"}`},
		!!prepared && h("button", {"type": "button", "class": "prepare", "ariaPressed": `${isReady}`, "title": isReady ? "Prepared" : "Prepare", "ariaLabel": `${ent.name} is prepared`, "data-key": `prepare/${ent.name}`, "onclick": () => toggle(prepared, session, refOf(ent))}, h("span", {class: "mark"}, icon("check"))),
		h("button", {type: "button", class: "line-main", onclick: open},
			colored(h("span", {class: "spell-school", title: schoolOf(ent)}, symbol("school", schoolOf(ent))), "school", schoolOf(ent)),
			h("span", {class: "line-name"}, h("span", {}, ent.name, " ", spellMarks(short)), h("small", {}, [isShort ? spell.level ? spellLevelName(spell.level) : "Cantrip" : short.time, short.range, mode === "added" && "Added by you"].filter(Boolean).join(" · "))),
		),
		h("span", {class: "spell-numbers"},
			!!ent.spellAttack?.length && checkButton(session, ent.name, it => (it.spellcasting.sources.find(({id}) => id === source.id) ?? source).attack, {next}),
			!!save && colored(h("span", {class: "save-chip", title: `The target makes a ${ABILITY_NAMES[abilityId]} save against ${source.dc.value}`}, abilityId.toUpperCase(), h("b", {}, source.dc.value)), "ability", ABILITY_NAMES[abilityId]),
			!!dice && diceButton(session, ent.name, dice.dice, dice),
		),
		!!use?.id && drawPips(use.max, session.character.state.uses[use.id] ?? 0, count => session.change(({state}) => { if (count) state.uses[use.id] = count; else delete state.uses[use.id]; }), ent.name),
		isReady || short.isRitual ? castButton(session, spell) : null,
	);
}

/* ----- Slots ----- */

/** The levels to show: of the spells, and of the slots. */
function levelsOf ({sheet}) {
	const {sources, slots, pact} = sheet.spellcasting;
	return [...new Set([...sources.flatMap(it => it.spells.map(spell => spell.level)), ...slots.map((_, i) => i + 1), ...(pact ? [pact.level] : [])])].sort((a, b) => a - b);
}

/** "1st level", with a point for each slot. */
function drawLevelHead (session, level) {
	const {slots, pact} = session.sheet.spellcasting;
	const {state} = session.character;
	const pips = (id, max, used, label) => h("span", {class: "slots"}, h("small", {}, `${max - used} of ${max} ${label}`), drawPips(max, used, count => session.change(it => setSlots(it, id, max, count)), `Slots ${id}`));
	return h("header", {class: "level-head"},
		h("h3", {}, level ? spellLevelName(level) : "Cantrips"),
		level > 0 && !!slots[level - 1] && pips(level, slots[level - 1], state.slots[level] ?? 0, "slots"),
		pact?.level === level && pips(PACT, pact.count, state.pactSlots, "pact slots"),
	);
}

const loading = ({books}) => books.isLoaded("spell") ? null : h("p", {class: "hint"}, "Loading the spells...");
const hasSpells = ({sheet}) => !!sheet.spellcasting.sources.length;
const allSpells = ({sheet}) => sheet.spellcasting.sources.flatMap(source => source.spells.map(spell => ({spell, source})));

/* ----- The cards ----- */

const drawNumbers = (session, source) => h("div", {class: "caster"},
	h("strong", {}, source.label),
	h("button", {type: "button", title: "Where it comes from", onclick: () => showNumber(session, "Spell save DC", it => it.spellcasting.sources.find(({id}) => id === source.id).dc, {isPlain: true, key: "spell.dc"})}, "Save DC ", h("b", {}, source.dc.value)),
	h("span", {}, "Attack ", checkButton(session, `${source.label} spell attack`, it => it.spellcasting.sources.find(({id}) => id === source.id).attack, {key: "spell.attack"})),
);

/** For the Main tab: the slots, and the spells by name. */
export const spells = {
	title: "Spells",
	isShown: hasSpells,
	draw: session => loading(session) ?? [
		session.sheet.spellcasting.sources.map(it => drawNumbers(session, it)),
		levelsOf(session).map(level => h("div", {class: "spell-level"},
			drawLevelHead(session, level),
			h("div", {class: "names"}, allSpells(session).filter(({spell}) => spell.level === level && spell.isPrepared !== false).map(({spell: {ent}}) => colored(h("button", {type: "button", class: "is-tinted", title: schoolOf(ent), onclick: () => showEntry("spell", ent)}, symbol("school", schoolOf(ent)), ent.name), "school", schoolOf(ent)))),
		)),
	],
};

export const spellList = {
	title: "Spells",
	drawActions: session => h("button", {type: "button", class: "text-button", onclick: () => addSpells(session)}, icon("add"), "Add any spell"),
	draw: session => loading(session) ?? levelsOf(session).map(level => h("div", {class: "spell-level"},
		drawLevelHead(session, level),
		allSpells(session).filter(({spell}) => spell.level === level).map(({spell, source}) => drawSpellRow(session, spell, source, {prepared: spell.mode === "book" ? session.sheet.choices.find(it => it.id === `${source.casterId}/prepared`) : null})),
	)),
};

const choicesOf = ({sheet}, source) => sheet.choices.filter(it => it.step === "spells" && it.from === source.label);
const progressOf = ({label, picked, count}) => `${label}: ${picked.length} of ${count}`;

/** Learn other spells, or prepare them: the same choices as in the creator. */
const showChoices = (session, id) => {
	const get = () => session.sheet.spellcasting.sources.find(it => it.id === id);
	showDetails({title: `Spells of ${get().label}`, isWide: true, draw: () => get() && h("div", {class: "spell-choices"}, choicesOf(session, get()).map(it => drawChoice(it, session)))});
};

/** What the character casts with, and which spells it knows or has prepared. */
export const casting = {
	title: "Spellcasting",
	draw: session => session.sheet.spellcasting.sources.map(source => {
		const choices = choicesOf(session, source);
		return h("div", {class: "part"},
			drawNumbers(session, source),
			h("p", {class: "hint"}, `With ${ABILITY_NAMES[source.ability]}`),
			choices.map(it => h("p", {class: it.missing ? "is-open" : ""}, progressOf(it))),
			!!choices.length && h("button", {type: "button", class: "button", onclick: () => showChoices(session, source.id)}, choices.some(it => it.id.endsWith("/prepared")) ? "Prepare or change spells" : "Change spells"),
		);
	}),
};

/** Add a spell that no choice gives, such as one a scroll or a blessing taught. */
export function addSpells (session) {
	const {books, sheet} = session;
	const classes = sheet.spellcasting.sources.filter(it => it.id.startsWith("class/"));
	let to = classes[0]?.id ?? null;
	showBrowser({
		title: "Add any spell",
		kind: "spell",
		getList: opts => books.list("spell", opts),
		filters: Array.from({length: 10}, (_, level) => [level ? spellLevelName(level) : "Cantrips", it => it.level === level]),
		drawInfo: ent => [(ent.damageInflict ?? []).slice(0, 3).map(it => symbol("damage", it)), spellMarks(shortSpell(ent)), h("span", {}, ent.level ? spellLevelName(ent.level) : "Cantrip"), h("span", {class: "book"}, bookShort(ent.source))],
		top: classes.length > 1 && h("label", {class: "field"}, h("span", {class: "label"}, "Cast them as"), h("select", {onchange: evt => { to = evt.target.value; }}, classes.map(it => h("option", {value: it.id}, it.label)))),
		add: ent => session.change(it => { if (!it.spells.some(own => own.ref === refOf(ent))) it.spells.push({ref: refOf(ent), to}); }),
	});
}
