import assert from "node:assert/strict";
import fs from "node:fs";
import {test} from "node:test";
import {isSame} from "../editor/fields.js";
import {describeGroup, getGroups, getNumber, makeSpell, newSpellList, parseSpell, setAbility, setGroups, setNumber} from "../editor/spells.js";
import {readJson} from "./site.mjs";

const lists = fs.globSync(["data/bestiary/bestiary-*.json", "homebrew/*.json"]).flatMap(file => readJson(file).monster ?? []).flatMap(it => Array.isArray(it.spellcasting) ? it.spellcasting : []);

test("every spell list goes through the groups unchanged", () => {
	assert.ok(lists.length > 1000);
	const withoutNotes = ({footerEntries, ...list}) => list;
	for (const list of lists) assert.ok(isSame(withoutNotes(setGroups(structuredClone(list), getGroups(list))), withoutNotes(list)), JSON.stringify(list));
});

test("every spell in them stays the same", () => {
	let count = 0;
	for (const {link, ...spell} of lists.flatMap(getGroups).flatMap(it => it.spells).map(it => ({...parseSpell(it), orig: it}))) {
		if (!link) continue;
		const again = parseSpell(makeSpell({link, ...spell}));
		assert.deepEqual([again.link, again.level, again.note], [link, spell.level, spell.note], spell.orig);
		count++;
	}
	assert.ok(count > 5000);
});

test("groups: how often, shared or not, and spell slots", () => {
	const groups = [
		{use: "will", spells: ["{@spell light}"]},
		{use: "daily", count: 3, isEach: false, spells: ["{@spell fireball}", "{@spell fly}"]},
		{use: "daily", count: 1, isEach: true, spells: ["{@spell wish}", "{@spell gate}"]},
		{use: "slots", level: 2, count: 3, spells: ["{@spell web}"]},
	];
	const list = setGroups({name: "Spellcasting"}, groups);
	assert.deepEqual(list, {
		name: "Spellcasting",
		will: ["{@spell light}"],
		daily: {3: ["{@spell fireball}", "{@spell fly}"], "1e": ["{@spell wish}", "{@spell gate}"]},
		spells: {2: {slots: 3, spells: ["{@spell web}"]}},
		footerEntries: ["The 3/day spells share their uses: casting any one of them spends one of the 3."],
	});
	assert.deepEqual(getGroups(list), groups);
	assert.deepEqual(groups.map(describeGroup), ["At will", "3/day, shared", "1/day each", "Level 2 (3 slots)"]);
	// The note goes when nothing is shared anymore; other text stays
	list.footerEntries.push("Own text.");
	assert.deepEqual(setGroups(list, [{...groups[1], isEach: true}]), {name: "Spellcasting", daily: {"3e": groups[1].spells}, footerEntries: ["Own text."]});
});

test("spells: the level they are cast at, and a note", () => {
	const link = "{@spell fireball|phb}";
	assert.equal(makeSpell({link, level: 5, note: "self only"}), "{@spell fireball|phb} (level 5 version, self only)");
	for (const txt of ["(level 5 version, self only)", "(5th-level version, self only)", "(as a 5th-level spell, self only)"]) {
		const {name, level, note} = parseSpell(`${link} ${txt}`);
		assert.deepEqual([name, level, note], ["fireball", 5, "self only"], txt);
	}
	assert.deepEqual(parseSpell("anything else"), {link: null, name: "anything else", level: null, note: ""});
});

test("a new list, and the numbers in its introduction", () => {
	const list = newSpellList({name: "the mage", ability: "int", dc: 14, hit: 6, displayAs: "action"});
	assert.match(list.headerEntries[0], /^The mage casts .* using Intelligence .*\{@dc 14\}, \{@hit 6\}/);
	assert.deepEqual([getNumber(list, "dc"), getNumber(list, "hit"), list.displayAs], ["14", "6", "action"]);
	setNumber(list, "dc", 18);
	setAbility(list, "cha");
	assert.match(list.headerEntries[0], /using Charisma .*\{@dc 18\}/);
	assert.equal(getNumber({}, "dc"), null);
});
