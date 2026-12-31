import {ABILITIES, ABILITY_NAMES, SENSES, SKILLS, TOOLS, sentence} from "../model/rules.js";
import {ARMOR_CATEGORIES, armorCategoryOf} from "../model/item-kinds.js";
import {colored, symbol} from "../../tools/shared/symbols.js";
import {h, icon, iconButton, labelled, pAsk} from "../../tools/shared/dom.js";
import {DAMAGE_TYPES} from "../model/equipment.js";
import {checkButton} from "../rolls.js";
import {segments} from "../view.js";
import {showNumber} from "../details.js";

/** Abilities, saves and skills, and what the character is proficient with or resistant to. */

export const abilities = {
	title: "Abilities",
	draw: session => {
		const {sheet} = session;
		return h("div", {class: "abilities"}, ABILITIES.map(([id, name], i) => {
			const {score} = sheet.abilities[id];
			const {isProficient} = sheet.saves[id];
			return colored(h("div", {"class": "ability", "data-tour": !i && "ability"},
				h("button", {type: "button", class: "ability-name", title: "Where it comes from", onclick: () => showNumber(session, name, it => it.abilities[id].total, {isPlain: true, key: id})}, symbol("ability", name), name),
				checkButton(session, `${name} check`, it => it.checks[id], {key: `check.${id}`}),
				h("small", {}, score),
				h("div", {class: `ability-save ${isProficient ? "is-proficient" : ""}`},
					h("button", {type: "button", title: isProficient ? "Proficient" : "Where it comes from", onclick: () => showNumber(session, `${name} saving throw`, it => it.saves[id].total, {key: `save.${id}`})}, "Save"),
					checkButton(session, `${name} save`, it => it.saves[id].total, {key: `save.${id}`}),
				),
			), "ability", name);
		}));
	},
};

const RANKS = ["Not proficient", "Proficient", "Expertise"];
function drawSkill (session, name, {isGrouped}) {
	const {ability, rank} = session.sheet.skills[name];
	const show = () => showNumber(session, sentence(name), it => it.skills[name].total, {key: `skill.${name}`});
	return h("div", {class: "skill"},
		h("button", {type: "button", class: "skill-name", onclick: show}, h("span", {class: `rank is-${rank}`, title: RANKS[rank]}), symbol("skill", name), sentence(name)),
		!isGrouped && colored(h("small", {}, ability.toUpperCase()), "ability", ABILITY_NAMES[ability]),
		checkButton(session, sentence(name), it => it.skills[name].total, {key: `skill.${name}`}),
	);
}

export const skills = {
	title: "Skills",
	drawActions: session => segments([["stat", "By stat"], ["name", "A–Z"]], session.character.view.skills ?? "stat", id => session.look(view => { view.skills = id; })),
	draw: session => {
		const isGrouped = (session.character.view.skills ?? "stat") === "stat";
		const names = Object.keys(SKILLS);
		return [
			h("div", {class: "skill-groups"}, isGrouped
				? ABILITIES.map(([id, name]) => [id, name, names.filter(it => SKILLS[it] === id)]).filter(([,, list]) => list.length).map(([, name, list]) => colored(h("div", {class: "skill-group"}, h("h3", {}, name), list.map(it => drawSkill(session, it, {isGrouped}))), "ability", name))
				: h("div", {class: "skill-group"}, names.map(it => drawSkill(session, it, {isGrouped})))),
			h("div", {class: "passives"}, Object.entries(session.sheet.passives).map(([name, total]) => h("button", {type: "button", onclick: () => showNumber(session, `Passive ${name}`, it => it.passives[name], {isPlain: true, key: `passive.${name}`})}, h("b", {}, total.value), h("span", {}, `Passive ${name}`)))),
		];
	},
};

/* ----- Proficiencies, defenses and senses ----- */

const KINDS = {
	defenses: [["resist", "Resistance"], ["immune", "Immunity"], ["conditionImmune", "Immunity to a condition"], ["vulnerable", "Vulnerability"], ["darkvision", "Darkvision"], ["blindsight", "Blindsight"], ["tremorsense", "Tremorsense"], ["truesight", "Truesight"]],
	proficiencies: [["skill", "Skill"], ["expertise", "Expertise"], ["save", "Saving throw"], ["armor", "Armor"], ["weapon", "Weapon"], ["mastery", "Weapon mastery"], ["tool", "Tool"], ["language", "Language"], ["other", "Something else"]],
};
const ALL_KINDS = Object.values(KINDS).flat().map(([id]) => id);
/** Those of a card, with the senses of custom books, which are any other kinds with a number of feet. */
const kindsOf = (id, names) => id === "defenses" ? [...KINDS[id], ...[...new Set(names)].filter(it => !ALL_KINDS.includes(it)).map(it => [it, sentence(it)])] : KINDS[id];
const isSense = kind => SENSES.includes(kind) || !ALL_KINDS.includes(kind);
const PLURALS = {resist: "Resistances", immune: "Immunities", conditionImmune: "Can't be", vulnerable: "Vulnerabilities", armor: "Armor", weapon: "Weapons", mastery: "Weapon masteries", tool: "Tools", language: "Languages", other: "Others"};
/** Only these show on the sheet by name: skills and saves are elsewhere. */
const isShown = kind => kind in PLURALS;

function suggestionsFor (kind, books) {
	const namesOf = list => list.map(it => it.name.toLowerCase());
	if (["resist", "immune", "vulnerable"].includes(kind)) return Object.values(DAMAGE_TYPES);
	if (kind === "skill" || kind === "expertise") return Object.keys(SKILLS);
	if (kind === "save") return ABILITIES.map(([, name]) => name);
	if (kind === "armor") return [...new Set(["light", "medium", "heavy", "shield", ...ARMOR_CATEGORIES.map(([id]) => id), ...books.list("item").map(armorCategoryOf).filter(Boolean)])];
	if (kind === "weapon") return ["simple", "martial", ...namesOf(books.weaponKinds())];
	if (kind === "mastery") return namesOf(books.weaponKinds().filter(it => it.mastery));
	if (kind === "tool") return [...TOOLS.anyTool, ...namesOf(books.ownTools())];
	if (kind === "language") return namesOf(books.list("language"));
	if (kind === "conditionImmune") return books.conditions();
	return [];
}

/** Ask for something to add that isn't from a class or the like: a language learned, a blessing... */
async function pAddGrant (session, kinds) {
	const list = h("datalist", {id: "grant-names"});
	const kind = h("select", {onchange: () => fill()}, kinds.map(([id, label]) => h("option", {value: id}, label)));
	const name = h("input", {type: "text"});
	name.setAttribute("list", "grant-names");
	const fill = () => { list.replaceChildren(...[...new Set(suggestionsFor(kind.value, session.books))].map(value => h("option", {value}))); name.placeholder = isSense(kind.value) ? "How far, in feet" : "Name"; };
	fill();
	const nameOf = () => kind.value === "save" ? ABILITIES.find(([id, label]) => [id, label.toLowerCase()].includes(name.value.trim().toLowerCase()))?.[0] ?? "" : name.value.trim().toLowerCase();
	const answer = await pAsk({
		title: "Add to the character",
		content: h("div", {class: "fields"}, labelled("What", kind), labelled("Which", name), list),
		buttons: [["", "Cancel"], ["add", "Add", "main"]],
		check: () => !nameOf() ? "Fill in which one." : isSense(kind.value) && !/^\d+$/.test(nameOf()) ? "Enter a number of feet." : "",
	});
	if (answer) session.change(it => { it.grants.push({kind: kind.value, name: nameOf()}); });
}

function drawGrants (session, id) {
	const {sheet} = session;
	const isDefense = id === "defenses";
	const kinds = kindsOf(id, sheet.grants.filter(it => /^\d+$/.test(it.name)).map(it => it.kind));
	const removeOwn = (kind, name) => session.change(it => { it.grants = it.grants.filter(own => own.kind !== kind || own.name !== name); });
	const rows = kinds.map(([kind, label]) => {
		const all = sheet.grants.filter(it => it.kind === kind);
		if (isSense(kind)) {
			const own = all.find(it => it.isOwn);
			return [label, all.length ? [h("span", {class: "grant"}, `${Math.max(...all.map(it => Number(it.name)))} ft.`, own && iconButton("close", "Remove", () => removeOwn(kind, own.name)))] : []];
		}
		if (!isShown(kind)) return [label, all.filter(it => it.isOwn).map(it => h("span", {class: "grant"}, ABILITY_NAMES[it.name] ?? sentence(it.name), iconButton("close", "Remove", () => removeOwn(kind, it.name))))];
		const names = new Map(all.map(it => [it.filter ? "some others" : it.name, it]));
		if (kind === "tool") for (const it of sheet.grants) if (it.kind === "expertise" && !(it.name in SKILLS)) names.set(it.name, {...it, note: "expertise"});
		return [PLURALS[kind], [...names].map(([name, it]) => {
			const type = kind === "conditionImmune" ? "condition" : "damage";
			const el = h("span", {class: "grant", title: it.from}, isDefense && symbol(type, name), sentence(name), it.note && h("small", {}, it.note), it.isOwn && iconButton("close", "Remove", () => removeOwn(kind, name)));
			return isDefense ? colored(el, type, name) : el;
		})];
	}).filter(([, list]) => list.length);
	return rows.length ? h("dl", {class: "grants"}, rows.map(([label, list]) => h("div", {}, h("dt", {}, label), h("dd", {}, list)))) : h("p", {class: "hint"}, "None.");
}

const grantCard = (title, id) => ({
	title,
	drawActions: session => h("button", {type: "button", class: "text-button", onclick: () => pAddGrant(session, kindsOf(id, session.books.ownSenses()))}, icon("add"), "Add"),
	draw: session => drawGrants(session, id),
});
export const defenses = grantCard("Resistances and senses", "defenses");
export const proficiencies = grantCard("Proficiencies and languages", "proficiencies");
