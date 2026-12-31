import {CONDITIONS, RESTS, TARGETS, calculate, describeAmount, readAmount} from "../../../characters/model/bonuses.js";
import {ABILITIES, SKILLS} from "../../../characters/model/rules.js";
import {CUSTOM, FormError, choice, clone, group, hasOnly, isObject, part, setKey, text} from "../fields.js";
import {section} from "./base.js";
import {titled} from "./options.js";

/**
 * What an entry does to a character in the character app (characters/), where its text only says it in words.
 * It is stored in `foundryFlags.faleria`: a place that the format of the books leaves free, and that the site ignores.
 */

export const readRules = ent => ent.foundryFlags?.faleria ?? {};

/** Store one part of the rules, and leave nothing empty behind. */
export function setRule (out, key, val) {
	const rules = {...readRules(out)};
	setKey(rules, key, val);
	const flags = {...out.foundryFlags};
	setKey(flags, "faleria", rules);
	setKey(out, "foundryFlags", flags);
}

/** A field that is kept in the rules, instead of under a key of the entry. */
export const inRules = spec => ({
	...spec,
	keys: ["foundryFlags"],
	read: ent => spec.read(readRules(ent)),
	write: (out, val, orig) => {
		const rules = {...readRules(out)};
		spec.write(rules, val, readRules(orig));
		setRule(out, spec.id, rules[spec.id]);
	},
});

const TARGET_OPTIONS = [
	...TARGETS,
	...ABILITIES.flatMap(([id, name]) => [[id, `${name} score`, "Ability scores"], [`${id}.max`, `Highest ${name} score`, "Ability scores"]]),
	...ABILITIES.map(([id, name]) => [`save.${id}`, `${name} saves`, "Saving throws"]),
	...ABILITIES.map(([id, name]) => [`check.${id}`, `${name} checks`, "Ability checks"]),
	...titled(Object.keys(SKILLS)).map(([id, name]) => [`skill.${id}`, name, "Skills"]),
];

const isFormula = val => {
	try {
		return Number.isFinite(calculate(val, () => 1));
	} catch {
		return false;
	}
};
const toValue = (txt, label) => {
	txt = txt.trim().replace(/^\+/, "").toLowerCase();
	if (!isFormula(txt || "?")) throw new FormError(`${label}: "${txt}" isn't a number or a formula. Try 1, prof, level / 2 or 10 + dex.`);
	return /^-?\d+$/.test(txt) ? Number(txt) : txt;
};

/** What was typed: a number or formula, dice such as "1d4", "x2", or "advantage". */
function toAmount (txt) {
	const {value, ...amount} = readAmount(txt);
	return Object.keys(amount).length ? amount : {value: toValue(txt, "Bonuses")};
}

/** [{to: "ac", value: "1", when: ""}], with the amount as text while it is edited. */
const bonuses = {
	id: "bonuses",
	label: "Bonuses",
	widget: "bonuses",
	keys: ["foundryFlags"],
	isWide: true,
	blank: [],
	targets: TARGET_OPTIONS,
	conditions: [["", "Always"], ...CONDITIONS],
	hint: "A number, a formula such as level / 2, dice such as 1d4, x2, or advantage",
	read: ent => {
		const {bonuses: val = []} = readRules(ent);
		const isSimple = it => hasOnly(it, ["to", "value", "dice", "times", "mode", "when"]) && TARGET_OPTIONS.some(([id]) => id === it.to) && ["string", "number"].includes(typeof (it.value ?? it.dice ?? it.times ?? it.mode)) && [undefined, ...CONDITIONS.map(([id]) => id)].includes(it.when);
		return val.every(isSimple) ? val.map(it => ({to: it.to, value: it.value === undefined ? describeAmount(it) : String(it.value), when: it.when ?? ""})) : CUSTOM;
	},
	write: (out, val) => setRule(out, "bonuses", val.length ? val.map(it => ({to: it.to, ...toAmount(it.value), ...(it.when ? {when: it.when} : {})})) : null),
};

const uses = group("uses", "Uses", [
	part("max", "Can be used", text, {isShort: true, placeholder: "e.g. 1 or prof"}),
	part("per", "times per", choice(RESTS), {isShown: ({max}) => !!max.trim()}),
], {
	keys: ["foundryFlags"],
	read: ent => {
		const {uses: val} = readRules(ent);
		if (val == null) return {max: "", per: "short"};
		return isObject(val) && hasOnly(val, ["max", "per"]) && RESTS.some(([id]) => id === val.per) ? {max: String(val.max), per: val.per} : CUSTOM;
	},
	write: (out, {max, per}) => setRule(out, "uses", max.trim() ? {max: toValue(max, "Can be used"), per} : null),
});

const unarmed = group("unarmed", "Unarmed strikes", [
	part("die", "Unarmed strikes deal", choice([[null, "The usual damage"], ...[4, 6, 8, 10, 12].map(it => [it, `1d${it}`])])),
	part("isDex", "with Strength or Dexterity", {widget: "check", blank: false}, {isShown: ({die}) => !!die}),
], {
	keys: ["foundryFlags"],
	read: ent => {
		const {unarmed: val} = readRules(ent);
		if (val == null) return {die: null, isDex: false};
		return hasOnly(val, ["die", "abilities"]) && [4, 6, 8, 10, 12].includes(val.die) && ["", "dex"].includes((val.abilities ?? []).join()) ? {die: val.die, isDex: !!val.abilities?.length} : CUSTOM;
	},
	write: (out, {die, isDex}) => setRule(out, "unarmed", die ? {die, ...(isDex ? {abilities: ["dex"]} : {})} : null),
});

export const effectFields = [bonuses, uses, unarmed].map(it => ({...it, blank: clone(it.blank)}));

/** The section that forms have for it. */
export const effectsSection = (opts = {}) => section("In the character app", effectFields, {
	isFolded: true,
	hint: "What the character app should work out by itself. A value is a number, or a formula with level, prof (proficiency bonus) and str, dex, con, int, wis, cha.",
	...opts,
});
