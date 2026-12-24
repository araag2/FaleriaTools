import {ABILITIES, CONDITIONS, SKILLS, modifier, sentence} from "../model/rules.js";
import {COSTS, DEFENSES, LIMITS, WAYS, addDefense, addPart, defensesOf, namePart, removeDefense, removePart, setAbility, setArmor, setCasting, setHitPoints, setInitiativeBonus, setPartDamage, setPartEntries, setPartHit, setPartSave, setSavingThrow, setSkill, setSpeed, speedOf, splitName} from "../model/encounter/monster.js";
import {changeMonsters, find, ofItsKind, rename} from "../model/encounter/encounter.js";
import {checkOf, isLegendary, saveOf} from "../model/creatures.js";
import {entriesToText, textToEntries} from "../../tools/shared/text.js";
import {fill, segments, signed} from "../view.js";
import {h, icon, iconButton, labelled} from "../../tools/shared/dom.js";
import {phaseAfter, setPhases} from "../model/encounter/phases.js";
import {toTags, toWords} from "../model/creature-text.js";
import {DAMAGES} from "../creature.js";
import {DAMAGE_TYPES} from "../model/equipment.js";
import {colored} from "../../tools/shared/symbols.js";
import {shortDice} from "../model/dice.js";
import {tokenOf} from "./token.js";
import {useMark} from "../marks.js";

/** Changing a monster, in the place of its stat block. Everything counts at once, for this one or for all of its kind. */

export function startEditing (session, id) {
	session.ui.editing = {id, isAll: false};
	session.open(id);
}
export function addBossPhase (session, {id, hp}) {
	session.change(it => setPhases(it, [id], [...find(it, id).phases, phaseAfter(find(it, id).phases, hp)]));
	startEditing(session, id);
	focusField(`phase/${find(session.encounter, id).phases.at(-1).id}/name`);
}
export function stopEditing (session) {
	session.ui.editing = null;
	session.show();
}

/* ----- Fields ----- */

const readWhole = txt => /^\s*[+\-−]?\d{1,4}\s*$/.test(txt) ? Number(txt.replace("−", "-")) : null;
const readAtLeast = least => txt => { const value = readWhole(txt); return value === null || value < least ? null : value; };
/** Without one, a speed is gone. */
const readSpeed = txt => txt.trim() ? readAtLeast(0)(txt) : 0;
const readName = txt => txt.trim() || null;
/** "2d6 + 3", or null as long as it isn't one. */
const readDamage = txt => /^[\dd\s+\-−]+$/.test(txt) && shortDice(txt) !== "0" ? shortDice(txt) : null;

/**
 * What the fields of a monster have in common. While the DM types, nothing is drawn again: `sync` calls everything that was given to `onSync`,
 * which brings the other fields up to date, as a higher Strength also changes saving throws.
 */
class Form {
	#syncs = [];

	/** `ids` are all that get the changes that are made to `fighter`. */
	constructor (session, fighter, ids) { Object.assign(this, {session, fighter, ids}); }

	/** The fighter with all changes so far. */
	get now () { return this.session.fighter(this.fighter.id) ?? this.fighter; }

	onSync (fn) {
		fn();
		this.#syncs.push(fn);
	}

	/** `fn(ent)` gives what gets different, as in model/encounter/monster.js. With a `key`, it is for typing. */
	change (fn, key = null) { this.changeAll(it => changeMonsters(it, this.ids, one => this.session.entryOf(one), fn), key); }
	changeAll (fn, key = null) {
		this.session.change(fn, {key});
		if (key) for (const fn of this.#syncs) fn();
	}

	/** An input that shows `get(fighter)`. What is typed goes to `set(value, key)` once `read` can read it. */
	input (key, label, get, read, set, {tag = "input", ...props} = {}) {
		const el = h(tag, {...tag === "input" && {type: "text"}, "ariaLabel": label, "title": label, "autocomplete": "off", "data-key": `edit/${key}`, ...props});
		const show = () => { if (el !== document.activeElement) el.value = get(this.now) ?? ""; };
		el.oninput = () => {
			const value = read(el.value);
			if (value !== null) set(value, `edit/${key}`);
		};
		el.onblur = show;
		this.onSync(show);
		return el;
	}

	number (key, label, get, set, {read = readWhole, ...props} = {}) {
		return this.input(key, label, get, read, (value, typing) => this.change(ent => set(ent, value), typing), {inputMode: "numeric", class: "is-number", ...props});
	}

	select (key, label, options, value, pick, props = {}) {
		const el = h("select", {"ariaLabel": label, "title": label, "data-key": `edit/${key}`, "onchange": () => pick(options[el.selectedIndex][0]), ...props}, options.map(([id, name]) => h("option", {selected: id === value}, name)));
		return el;
	}

	/** Several things, each with a way to remove it, and a menu to add more: `known` are [label, remove, more to show]. */
	list (key, label, known, options, add) {
		return h("div", {class: "picked-chips"},
			known.map(([name, remove, more = null]) => h("span", {class: "pick"}, h("span", {class: "pick-name"}, name), more, iconButton("close", `Remove ${name}`, remove))),
			this.select(key, label, [["", label], ...options.map(it => [it, sentence(it)])], "", add, {class: "adder"}),
		);
	}
}

/* ----- What it is ----- */

const drawNumbers = form => h("div", {class: "edit-numbers"},
	labelled("Hit points", form.number("hp", "Hit points", it => it.hp, (_, val) => setHitPoints(val), {read: readAtLeast(1)})),
	labelled("Armor class", form.number("ac", "Armor class", it => it.ac, (_, val) => setArmor(val), {read: readAtLeast(0)})),
	labelled("Initiative", form.number("initiative", "Initiative", it => signed(it.roll.bonus), (_, val) => setInitiativeBonus(val))),
);

const drawSpeeds = form => h("div", {class: "edit-numbers"}, WAYS.map(way => labelled(sentence(way), form.number(`speed/${way}`, `${sentence(way)} speed`, it => speedOf(it.ent, way), (ent, val) => setSpeed(ent, way, val), {read: readSpeed, placeholder: "–"}))));

const drawAbilities = form => h("div", {class: "summon-abilities edit-abilities"}, ABILITIES.map(([ability, name]) => {
	const bonus = h("span", {class: "edit-modifier"});
	form.onSync(() => { bonus.textContent = signed(modifier(form.now.abilities[ability])); });
	return colored(h("div", {class: "ability"},
		h("span", {class: "ability-name", title: name}, ability.toUpperCase()),
		form.number(`ability/${ability}`, name, it => it.abilities[ability], (ent, val) => setAbility(ent, ability, val), {read: readAtLeast(1)}),
		bonus,
		h("label", {class: "edit-save"}, h("span", {}, "Save"), form.number(`save/${ability}`, `${name} save`, it => signed(saveOf(it, ability)), (ent, val) => setSavingThrow(ent, ability, val))),
	), "ability", name);
}));

function drawSkills (form) {
	const {fighter: {skills, prof}} = form;
	const known = Object.keys(skills).map(skill => [
		sentence(skill),
		() => form.change(ent => setSkill(ent, skill, null)),
		form.number(`skill/${skill}`, sentence(skill), it => signed(it.skills[skill] ?? 0), (ent, val) => setSkill(ent, skill, val), {class: "pick-bonus"}),
	]);
	return form.list("add/skill", "Add a skill", known, Object.keys(SKILLS).filter(it => !(it in skills)), skill => form.change(ent => setSkill(ent, skill, checkOf(form.now, SKILLS[skill]) + prof)));
}

const drawDefenses = form => h("div", {class: "edit-defenses"}, DEFENSES.map(([prop, label]) => {
	const known = defensesOf(form.fighter.ent, prop);
	const all = prop === "conditionImmune" ? [...CONDITIONS, "exhaustion"] : Object.values(DAMAGE_TYPES).sort();
	return h("div", {},
		h("span", {class: "label"}, label),
		form.list(`add/${prop}`, "Add", known.map((it, i) => [sentence(it), () => form.change(ent => removeDefense(ent, prop, i))]), all.filter(it => !known.includes(it)), type => form.change(ent => addDefense(ent, prop, type))),
	);
}));

/** The DM goes on with something that was just added. */
function focusField (key) {
	const field = document.querySelector(`[data-key="edit/${key}"]`);
	field?.focus();
	field?.select();
	field?.closest(".edit-part")?.scrollIntoView({block: "nearest"});
}

/* ----- What a boss does once it is hurt ----- */

/** These belong to the fighter and not to its entry, so all of them are stored as a list each time. */
function drawPhases (form) {
	const {session, fighter: {id, hp, isMinion}} = form;
	const list = () => find(session.encounter, id).phases;
	const change = (fn, typing) => form.changeAll(it => setPhases(it, form.ids, fn(find(it, id).phases)), typing);
	const add = () => {
		change(all => [...all, phaseAfter(all, hp)]);
		focusField(`phase/${list().at(-1).id}/name`);
	};
	const drawOne = ({id: phaseId}, i) => {
		const get = prop => list().find(it => it.id === phaseId)?.[prop];
		const input = (prop, label, read, props) => form.input(`phase/${phaseId}/${prop}`, label, () => get(prop), read, (value, typing) => change(all => all.map(it => it.id === phaseId ? {...it, [prop]: value} : it), typing), props);
		return h("div", {class: "edit-part"},
			h("div", {class: "edit-part-head"},
				input("name", "Name", txt => txt.trim(), {placeholder: `Phase ${i + 2}`, maxLength: 60}),
				iconButton("remove", "Remove this phase", () => change(all => all.filter(it => it.id !== phaseId))),
			),
			h("div", {class: "edit-rolls"},
				h("label", {}, h("span", {class: "label"}, "Begins at"), input("at", "Hit points at which it begins", readAtLeast(0), {class: "is-number", inputMode: "numeric"}), h("span", {class: "label"}, "hit points")),
				h("label", {title: "Its hit points are full again then, with this number. Leave it empty if they stay as they are"}, h("span", {class: "label"}, "New hit points"), input("hp", "New hit points", txt => readAtLeast(0)(txt || "0"), {class: "is-number", inputMode: "numeric", placeholder: "–"})),
			),
			input("note", "What happens then", txt => txt, {tag: "textarea", rows: 2, placeholder: "What happens then, to remind you: it grows wings, two more kobolds come..."}),
		);
	};
	return !isMinion && h("section", {class: "edit-section"},
		h("h3", {}, "Phases of a boss", h("button", {"type": "button", "class": "text-button", "data-key": "edit/add/phase", "onclick": add}, icon("add"), "Add")),
		list().map(drawOne),
	);
}

/* ----- What it can do ----- */

/** [where it is in the entry, unit, what a new one is called, heading] */
const KINDS = [["action", "action", "New action"], ["bonus", "bonus", "New bonus action"], ["reaction", "reaction", "New reaction"], ["legendary", "other", "New legendary action", "Legendary actions"], ["trait", "passive", "New trait", "Traits"], ["mythic", "mythic", "New mythic action", "Mythic actions"]];

/** A part in the fighter as it is now. */
const findPart = ({parts}, at) => parts.find(it => `${it.at}` === `${at}`);

/** To hit, damage and save. How many there are changes with the text. */
function drawRolls (form, at) {
	const key = at.join("/");
	const row = h("div", {class: "edit-rolls"});
	const of = fighter => findPart(fighter, at) ?? {};
	const setDamage = (i, more, typing) => form.change(ent => setPartDamage(ent, at, i, more && {...of(form.now).damage?.[i], ...more}), typing);
	const drawOne = ({type}, i) => h("span", {},
		form.input(`${key}/dice/${i}`, "Damage", it => of(it).damage?.[i]?.dice, readDamage, (dice, typing) => setDamage(i, {dice}, typing), {class: "is-dice"}),
		form.select(`${key}/type/${i}`, "Type of damage", DAMAGES, type, to => setDamage(i, {type: to})),
		iconButton("close", "Remove this damage", () => setDamage(i, null)),
	);
	const setSave = (more, typing) => form.change(ent => setPartSave(ent, at, {dc: 8 + form.fighter.prof + checkOf(form.now, "con"), ...of(form.now).save, ...more}), typing);
	let shown = null;
	form.onSync(() => {
		const {save, damage = []} = of(form.now);
		const look = `${damage.length}/${!!save}`;
		if (look === shown || row.contains(document.activeElement)) return;
		shown = look;
		fill(row,
			h("label", {}, h("span", {class: "label"}, "To hit"), form.number(`${key}/hit`, "To hit", it => of(it).hit == null ? "" : signed(of(it).hit), (ent, val) => setPartHit(ent, at, val), {placeholder: "–"})),
			h("div", {class: "edit-damage"},
				h("span", {class: "label"}, "Damage"),
				damage.map(drawOne),
				h("button", {"type": "button", "class": "text-button", "data-key": `edit/${key}/add`, "onclick": () => setDamage(damage.length, {dice: "1d6", type: null})}, icon("add"), damage.length ? "More" : "Add"),
			),
			h("div", {},
				h("span", {class: "label"}, "Save"),
				form.select(`${key}/save`, "Ability of the save", [...save ? [] : [["", "None"]], ...ABILITIES], save?.ability ?? "", ability => setSave({ability})),
				!!save && form.input(`${key}/dc`, "DC", it => of(it).save?.dc, readAtLeast(1), (dc, typing) => setSave({dc}, typing), {class: "is-number", inputMode: "numeric"}),
			),
		);
	});
	return row;
}

const drawCasting = (form, at) => h("div", {class: "edit-rolls"},
	h("label", {}, h("span", {class: "label"}, "Save DC"), form.number(`${at.join("/")}/dc`, "Save DC", it => findPart(it, at)?.spells.casting.dc, (ent, val) => setCasting(ent, at, {dc: val}), {read: readAtLeast(1)})),
	h("label", {}, h("span", {class: "label"}, "To hit"), form.number(`${at.join("/")}/hit`, "To hit", it => signed(findPart(it, at)?.spells.casting.attack ?? 0), (ent, val) => setCasting(ent, at, {attack: val}))),
);

function drawText (form, {entries}, at) {
	if (entriesToText(entries) === null) return h("p", {class: "hint"}, "This text has a table or something else that can't be typed here.");
	const get = it => toWords(entriesToText(findPart(it, at)?.entries) ?? "");
	return form.input(`${at.join("/")}/text`, "Text", get, txt => txt, (txt, typing) => form.change(ent => setPartEntries(ent, at, txt.trim() ? textToEntries(toTags(txt)) : []), typing), {tag: "textarea", rows: 3, placeholder: "Melee Weapon Attack: +5 to hit, reach 5 ft., one target. Hit: 2d6 + 3 slashing damage."});
}

function drawPart (form, part) {
	const {session, session: {ui: {openParts}}} = form;
	const {at, unit, spells} = part;
	const key = at.join("/");
	const nameOf = it => splitName(findPart(it, at)?.name ?? "");
	const [title, limit] = nameOf(form.fighter);
	const limits = [...isLegendary({unit}) ? COSTS : [], ...LIMITS, ...limit && ![...COSTS, ...LIMITS].includes(limit) ? [limit] : []];
	const isOpen = openParts.has(`edit/${key}`) || !part.entries.length;
	const toggle = () => {
		openParts[openParts.has(`edit/${key}`) ? "delete" : "add"](`edit/${key}`);
		session.show();
	};
	return h("div", {"class": "edit-part", "data-part": part.id},
		h("div", {class: "edit-part-head"},
			form.input(`${key}/name`, "Name", it => nameOf(it)[0], readName, (value, typing) => form.change(ent => namePart(ent, at, value, nameOf(form.now)[1]), typing)),
			!spells && form.select(`${key}/limit`, "How often it can be used", [["", "Any time"], ...limits.map(it => [it, it])], limit, value => form.change(ent => namePart(ent, at, nameOf(form.now)[0], value))),
			!spells && iconButton("open", isOpen ? "Close the text" : "Change the text", toggle, {"class": "icon-button act-open", "ariaExpanded": `${isOpen}`, "data-key": `edit/${key}/open`}),
			iconButton("remove", `Remove ${title}`, () => form.change(ent => removePart(ent, at)), {"data-key": `edit/${key}/remove`}),
		),
		spells ? drawCasting(form, at) : unit !== "passive" && drawRolls(form, at),
		isOpen && !spells && drawText(form, part, at),
	);
}

/** Few creatures have mythic actions. */
const drawParts = form => KINDS.filter(([prop]) => prop !== "mythic" || form.fighter.ent.mythic).map(([prop, unit, title, label]) => {
	const add = () => {
		form.change(ent => addPart(ent, prop, title));
		focusField(`${prop}/${form.now.ent[prop].length - 1}/name`);
	};
	return h("section", {class: "edit-section"},
		h("h3", {}, useMark(unit, {label}), h("button", {"type": "button", "class": "text-button", "data-key": `edit/add/${prop}`, "onclick": add}, icon("add"), "Add")),
		form.fighter.parts.filter(it => it.unit === unit).map(it => drawPart(form, it)),
	);
});

/* ----- All of it ----- */

export function drawEditor (session, fighter) {
	const {editing} = session.ui;
	const stored = find(session.encounter, fighter.id);
	const kin = ofItsKind(session.encounter, stored).map(it => it.id);
	const form = new Form(session, fighter, editing.isAll ? kin : [fighter.id]);
	const section = (title, content) => h("section", {class: "edit-section"}, h("h3", {}, title), content);
	const setAll = is => { editing.isAll = is; session.show(); };
	const setName = (value, typing) => form.changeAll(it => { for (const id of form.ids) rename(it, id, value); }, typing);
	const reset = () => form.changeAll(it => { for (const id of form.ids) find(it, id).changes = {}; });
	return [
		h("header", {class: "fighter-head"},
			tokenOf(fighter, "head"),
			h("div", {class: "fighter-who"}, form.input("name", "Name", it => it.base, readName, setName, {class: "edit-name", maxLength: 60})),
			h("button", {"type": "button", "class": "button main", "data-key": "edit/done", "onclick": () => stopEditing(session)}, icon("check"), "Done"),
		),
		h("div", {class: "edit", onkeydown: evt => { if (evt.key === "Escape") { evt.stopPropagation(); stopEditing(session); } }},
			kin.length > 1 && h("div", {class: "edit-which"}, h("span", {class: "hint"}, "Change"), segments([[false, `Only ${fighter.name}`], [true, `All ${kin.length} of them`]], editing.isAll, setAll, {key: "edit/which"})),
			drawNumbers(form),
			section("Speed", drawSpeeds(form)),
			section("Abilities", drawAbilities(form)),
			section("Skills", drawSkills(form)),
			section("Defenses", drawDefenses(form)),
			drawParts(form),
			drawPhases(form),
			fighter.isChanged && h("button", {type: "button", class: "text-button", onclick: reset}, icon("undo"), stored.ref ? "Back to the book's numbers" : "Back to how it was"),
		),
	];
}
