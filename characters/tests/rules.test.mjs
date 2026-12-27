import {ALL_TARGETS, calculate} from "../model/bonuses.js";
import {featureRules} from "../model/feature-rules.js";
import {test} from "node:test";
import {books} from "./site.mjs";
import assert from "node:assert/strict";
import {ABILITIES, SKILLS} from "../model/rules.js";

/** The rules of the features themselves: that they belong to something in the books, and that nothing in them is misspelled. */

const namesIn = it => !it || typeof it !== "object" ? [] : Array.isArray(it) ? it.flatMap(namesIn) : [...it.name ? [it.name] : [], ...["entries", "items", "entry"].flatMap(key => namesIn(it[key]))];
const [CLASS, SUBCLASS] = ["class", "subclass"];
/** All rules: [where, name, rule, names of the parts that are there] */
function* allRules () {
	for (const [ref, rules] of Object.entries(featureRules[CLASS])) {
		const names = [books.get("class", ref)?.classFeatures, ...books.subclasses(ref).map(it => it.subclassFeatures)].flatMap(it => namesIn(it?.flat())); // some optional ones come with the subclasses
		for (const [name, rule] of Object.entries(rules)) yield [ref, name, rule, names];
	}
	for (const [key, rules] of Object.entries(featureRules[SUBCLASS])) {
		const [ref, sub] = key.split("/");
		const names = namesIn(books.subclass(ref, sub)?.subclassFeatures.flat());
		for (const [name, rule] of Object.entries(rules)) yield [key, name, rule, names];
	}
	const everywhere = books.list("class", {isWithHidden: true}).flatMap(it => [it.classFeatures, ...books.subclasses(`${it.name}|${it.source}`).map(sub => sub.subclassFeatures)]).flatMap(it => namesIn(it.flat()));
	for (const [key, rule] of Object.entries(featureRules.option)) yield ["option", key.split("/")[1], rule, everywhere];
	for (const kind of ["feat", "optionalfeature"]) for (const [ref, rule] of Object.entries(featureRules[kind])) yield [kind, ref, rule, [books.get(kind, ref) && ref, ...namesIn(books.get(kind, ref))]];
}
const SPARE = /^(Interception|Superior Technique|Thrown Weapon Fighting|Unarmed Fighting|Archery|Defense|Dueling|Two-Weapon Fighting|[\w' -]+\|(PHB|TCE|XPHB))$/;

test("every rule is for something in the books", () => {
	const wrong = [];
	const isHidden = where => /^[^/]+\|\w+$/.test(where) && !books.list("class").some(it => `${it.name}|${it.source}` === where);
	for (const [where, name, rule, names] of allRules()) {
		if (isHidden(where) && !names.includes(name)) continue; // the site hides the class, and with it what other books add to it
		// Fighting styles and maneuvers are written once for all books, and not every book has all of them
		if (!names.includes(name) && !((where === "option" || where === "feat" || where === "optionalfeature") && SPARE.test(name))) wrong.push(`${where}: ${name}`);
		for (const part of Array.isArray(rule.parts) ? rule.parts : Object.keys(rule.parts ?? {})) if (!names.includes(part)) wrong.push(`${where}: ${name} / ${part}`);
	}
	assert.deepEqual(wrong, []);
});

const KEYS = `bonuses uses again atInitiative asks roll atLevel isSwitch lasts group swapsFreely whileOn whileRaging pool cost gives recover freeCast weapons unarmed attacks bonusAttack marks kinds isOffHandFull masteries parts
	element extendsDarkvision activation asBonus infuses infusesMore infusion masters form formMore isReliable skillProficiencies toolProficiencies languageProficiencies skillToolLanguageProficiencies armorProficiencies weaponProficiencies
	savingThrowProficiencies expertise resist immune conditionImmune darkvision blindsight truesight additionalSpells`.split(/\s+/);
const TARGETS = [
	...ALL_TARGETS.map(([id]) => id),
	..."attacks attunement critical.from critical.melee critical.ranged concentration ac.medium check.other spell.damage spell.healing passive.investigation passive.insight attack.unarmed damage.unarmed".split(" "),
	...ABILITIES.flatMap(([id]) => [id, `${id}.max`, `check.other.${id}`, `attack.melee.${id}`, `damage.melee.${id}`, `damage.ranged.${id}`]),
];
const CONDITIONS = ["on", "armor", "no armor", "no heavy armor", "heavy armor", "light or no armor", "shield", "no shield", "form", "raging", "concentrating", "one weapon", "two weapons"];
const NAMES = ["prof", "level", "class", "attuned", "speed", "hp", "pact", ...ABILITIES.map(([id]) => id)];

test("rules only say what the app understands", () => {
	const wrong = [];
	const check = (where, rule) => {
		const say = (what, it) => wrong.push(`${where}: ${what} ${JSON.stringify(it)}`);
		const formula = it => { try { calculate(it, name => NAMES.includes(name) || name.startsWith("'") ? 1 : undefined); } catch { say("formula", it); } };
		const when = it => { for (const one of [it ?? []].flat()) if (!CONDITIONS.includes(one) && !/^(with|holding) /.test(one)) say("when", one); };
		for (const key of Object.keys(rule)) if (!KEYS.includes(key)) say("key", key);
		for (const it of rule.bonuses ?? []) {
			if (!TARGETS.includes(it.to)) say("target", it.to);
			if (it.value !== undefined) formula(it.value);
			when(it.when);
		}
		for (const it of [rule.uses?.max, rule.uses?.most, rule.roll?.count, rule.roll?.plus, rule.recover?.levels]) if (it !== undefined) formula(it);
		if (rule.roll?.die !== undefined && rule.roll.die !== "pool") formula(rule.roll.die);
		if (rule.roll?.is && !["healing", "temporary", "reduction", "extra", "others", "shared"].includes(rule.roll.is)) say("roll", rule.roll.is);
		if (rule.uses && !["short", "long", "day", "turn", "never"].includes(rule.uses.per)) say("per", rule.uses.per);
		for (const it of [rule.roll, rule.bonusAttack, rule.unarmed, rule.weapons, ...rule.attacks ?? []]) when(it?.when);
		for (const it of rule.isReliable === true ? [] : rule.isReliable ?? []) if (!(it in SKILLS) && it !== "concentration") say("skill", it);
		if (rule.whileOn && !rule.isSwitch) say("whileOn", "without a switch");
		for (const it of Object.values(rule.atLevel ?? {})) check(where, {isSwitch: rule.isSwitch, ...it});
		for (const [name, it] of Array.isArray(rule.parts) ? [] : Object.entries(rule.parts ?? {})) check(`${where} / ${name}`, it);
	};
	for (const [where, name, rule] of allRules()) check(`${where}: ${name}`, rule);
	assert.deepEqual(wrong, []);
});

test("feats and options don't give what the books already do", () => {
	const wrong = [];
	for (const kind of ["feat", "optionalfeature"]) {
		for (const [ref, rule] of Object.entries(featureRules[kind])) {
			const ent = books.get(kind, ref);
			for (const key of Object.keys(rule)) if (ent?.[key] || (ent?.senses ?? []).some(it => it[key])) wrong.push(`${ref}: ${key}`);
		}
	}
	assert.deepEqual(wrong, []);
});
