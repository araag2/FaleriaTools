import {CUSTOM, FormError, choice, clone, combo, group, hasOnly, integer, isObject, isSame, list, parseNumber, part, same, setKey} from "../fields.js";
import {ABILITY_NAMES} from "./options.js";
import {ownOptions} from "./base.js";

/**
 * The spells that a race, class, feat and the like give: which, from what level, and how often. They are stored as the books have them (`additionalSpells`):
 *   [{"ability": "cha", "known": {"1": ["thaumaturgy#c"]}, "innate": {"3": {"daily": {"1": ["hellish rebuke#2"]}}}, "prepared": {"5": ["darkness"]}}]
 * by level, "_" for from the start. "#c" marks a cantrip, "#2" the level it is cast at, and "1e" is once for each of several spells.
 * In the form, each line is a set of spells that come at the same level and can be cast as often.
 */

const CASTER_CLASSES = ["Artificer", "Bard", "Cleric", "Druid", "Paladin", "Ranger", "Sorcerer", "Warlock", "Wizard"];
const ORDINALS = ["Cantrip", "1st level", "2nd level", "3rd level", "4th level", "5th level", "6th level", "7th level", "8th level", "9th level"];

const HOW = [
	["known", "Known: cantrips, or cast with spell slots"],
	["prepared", "Always prepared"],
	["will", "At will"],
	["daily", "A number of times per long rest"],
	["rest", "A number of times per short or long rest"],
	["ritual", "Only as rituals"],
];
const isCounted = how => ["daily", "rest"].includes(how);
const NEW_ROW = {what: "spells", spells: [], count: "1", spellLevel: 0, classes: [], from: "", how: "known", times: "1", at: ""};

const rowParts = [
	part("what", "Gives", choice([["spells", "These spells"], ["choice", "Spells that the player picks"]])),
	part("spells", "Spells", list([], {mustPick: "Add spells with \"Pick spells...\"."}), {
		isWide: true,
		placeholder: "Pick spells with the button",
		browse: {label: "Pick spells...", title: "Pick the spells", types: ["spell"], toValue: ({ent, source}) => `${ent.name}|${source}${ent.level === 0 ? "#c" : ""}`.toLowerCase()},
		describe: val => {
			const [name, source = "phb"] = val.split("#")[0].split("|");
			return `${name.replace(/(^|\s)[a-z]/g, it => it.toUpperCase())} (${source.toUpperCase()})`;
		},
		isShown: ({what}) => what === "spells",
	}),
	part("count", "How many", integer, {isShort: true, placeholder: "1", isShown: ({what}) => what === "choice"}),
	part("spellLevel", "Of level", choice(ORDINALS.map((it, i) => [i, it])), {isShown: ({what}) => what === "choice"}),
	part("classes", "From the list of", list(CASTER_CLASSES), {isWide: true, placeholder: "Any class", moreOptions: ownOptions("class", ({ent}) => ent.name), isShown: ({what}) => what === "choice"}),
	part("from", "From level", integer, {isShort: true, placeholder: "1"}),
	part("how", "How they are cast", choice(HOW), {isGrow: true}),
	part("times", "Times, each", combo(same(["1", "2", "3", "prof"])), {isShort: true, isShown: ({how}) => isCounted(how)}),
	part("at", "Cast at spell level", integer, {isShort: true, placeholder: "Its own", isShown: ({what, how}) => what === "spells" && !["known", "prepared"].includes(how)}),
];

/** The lines for one list of spells: those that are cast at another level, and those that players pick, have a line of their own. Null if a line can't show it. */
function readList (spells, shared) {
	const rows = [];
	for (const it of spells) {
		if (typeof it === "string") {
			const [, ref, mark = ""] = /^([^#]+)(?:#(.*))?$/.exec(it) ?? [];
			if (!ref || !/^(c|\d)?$/.test(mark)) return null;
			const at = mark === "c" ? "" : mark;
			const last = rows.at(-1);
			const spell = at ? ref : it;
			if (last?.what === "spells" && last.at === at) last.spells.push(spell);
			else rows.push({...NEW_ROW, ...shared, spells: [spell], at});
			continue;
		}
		const {choose, count = 1, ...rest} = it;
		const [, level, , classes = ""] = typeof choose === "string" ? /^level=(\d)(\|class=([^|=!]+))?$/.exec(choose) ?? [] : [];
		if (level === undefined || Object.keys(rest).length) return null;
		rows.push({...NEW_ROW, ...shared, what: "choice", count: String(count), spellLevel: Number(level), classes: classes ? classes.split(";") : []});
	}
	return rows;
}

function readSpells (val) {
	const out = {ability: [], rows: []};
	if (val == null) return out;
	if (!Array.isArray(val) || val.length !== 1 || !hasOnly(val[0], ["ability", "known", "innate", "prepared"])) return CUSTOM;
	const [{ability, ...modes}] = val;
	out.ability = isObject(ability) ? clone(ability.choose) : ability ? [ability] : [];
	if (!Array.isArray(out.ability) || !out.ability.every(it => ABILITY_NAMES.some(([ab]) => ab === it))) return CUSTOM;
	const add = (spells, shared) => {
		const rows = Array.isArray(spells) ? readList(spells, shared) : null;
		if (rows) out.rows.push(...rows);
		return !!rows;
	};
	for (const [mode, levels] of Object.entries(modes)) {
		for (const [key, given] of Object.entries(levels)) {
			if (!/^(\d+|_)$/.test(key)) return CUSTOM;
			const from = key === "_" ? "" : key;
			for (const [how, spells] of Object.entries(Array.isArray(given) ? {_: given} : given)) {
				if (how === "_") {
					if (mode === "innate" || !add(spells, {from, how: mode})) return CUSTOM;
				} else if (mode === "prepared") return CUSTOM; // both always prepared and free to cast now and then
				else if (isCounted(how)) {
					for (const [amount, list] of Object.entries(spells)) {
						const [, times, each] = /^(\d+|pb)(e?)$/.exec(amount) ?? [];
						// Without the "e", several spells share their uses
						if (!times || (!each && list.length > 1) || !add(list, {from, how, times: times === "pb" ? "prof" : times})) return CUSTOM;
					}
				} else if (!["will", "ritual"].includes(how) || !add(spells, {from, how})) return CUSTOM;
			}
		}
	}
	return out;
}

const toFilter = ({spellLevel, classes, count}) => {
	const num = parseNumber(count, "How many spells", {isInteger: true}) ?? 1;
	return {choose: `level=${spellLevel}${classes.length ? `|class=${classes.join(";")}` : ""}`, ...(num === 1 ? {} : {count: num})};
};

function writeSpells ({ability, rows}) {
	rows = rows.filter(it => it.what === "choice" || it.spells.length);
	if (!rows.length) return undefined;
	const lists = {known: {}, innate: {}, prepared: {}};
	for (const row of rows) {
		const from = parseNumber(row.from, "From level", {isInteger: true});
		if (from !== undefined && !(from >= 1 && from <= 20)) throw new FormError("Spells: \"From level\" must be from 1 to 20.");
		const at = parseNumber(row.at, "Cast at spell level", {isInteger: true});
		if (at !== undefined && !(at >= 1 && at <= 9)) throw new FormError("Spells: \"Cast at spell level\" must be from 1 to 9.");
		const isInnate = !["known", "prepared"].includes(row.how);
		const spells = row.what === "choice" ? [toFilter(row)] : row.spells.map(it => at && isInnate && !it.includes("#") ? `${it}#${at}` : it);
		const levels = lists[isInnate ? "innate" : row.how];
		const level = levels[from ?? "_"] ??= {};
		const all = isCounted(row.how) ? (level[row.how] ??= {}) : level;
		let key = isInnate ? row.how : "_";
		if (isCounted(row.how)) {
			const times = row.times.trim().toLowerCase() || "1";
			if (!/^([1-9]\d?|prof)$/.test(times)) throw new FormError(`Spells: how many times must be a number, or prof (got "${times}").`);
			key = times === "prof" ? "pbe" : `${times}e`;
		}
		(all[key] ??= []).push(...spells);
	}
	const out = {};
	if (ability.length) out.ability = ability.length > 1 ? {choose: clone(ability)} : ability[0];
	for (const [mode, levels] of Object.entries(lists)) {
		for (const [from, level] of Object.entries(levels)) {
			for (const how of ["daily", "rest"]) if (level[how]) level[how] = Object.fromEntries(Object.entries(level[how]).map(([times, spells]) => [spells.length > 1 ? times : times.slice(0, -1), spells]));
			if (isSame(Object.keys(level), ["_"])) levels[from] = level._;
		}
		setKey(out, mode, levels);
	}
	return [out];
}

/** Spells that come with it. `hint` says more about them for this type of entry. */
export const grantedSpells = ({hint = ""} = {}) => group("additionalSpells", "Spells", [
	{id: "ability", label: "Spellcasting ability (tick several to let players choose)", widget: "checks", options: ABILITY_NAMES, blank: []},
	{id: "rows", label: "", widget: "rows", blank: [], parts: rowParts, newRow: NEW_ROW, addLabel: "Add spells", isWide: true},
], {
	isWide: true,
	hint: `The character app adds them to the sheet from the level you set. ${hint}`.trim(),
	read: ent => readSpells(ent.additionalSpells),
	write: (out, val, orig) => {
		if (!isSame(val, readSpells(orig.additionalSpells))) setKey(out, "additionalSpells", writeSpells(val));
	},
});

/** The spells it gives, see `pointers` in base.js. */
export function grantedSpellPointers (ent) {
	const out = [];
	const walk = (holder, key) => {
		const val = holder[key];
		if (typeof val === "string") {
			const [, name, source, mark = ""] = /^([^|#]+)\|([^#]+)(#.*)?$/.exec(val) ?? [];
			if (name) out.push({prop: "spell", name, source, move: (...to) => { holder[key] = `${to.join("|").toLowerCase()}${mark}`; }});
		} else if (Array.isArray(val) || isObject(val)) for (const k of Object.keys(val)) if (k !== "ability" && k !== "name" && typeof val.choose !== "string") walk(val, k);
	};
	if (Array.isArray(ent.additionalSpells)) walk(ent, "additionalSpells");
	return out;
}
