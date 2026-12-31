import assert from "node:assert/strict";
import {test} from "node:test";
import {CUSTOM, Form, FormError, isSame} from "../editor/fields.js";
import {getType} from "../editor/types/index.js";

/** What entries give a character: proficiencies with things of the custom books, picks of any kind, senses and spells. */

const row = (prop, ent) => ({type: getType(prop), book: {id: "FBG"}, source: "FBG", name: ent.name, ent: {source: "FBG", ...ent}});
const inRules = rules => ({foundryFlags: {faleria: rules}});
const rows = [
	row("item", {name: "Bear Claw", type: "M", rarity: "none", weaponCategory: "martial"}),
	row("item", {name: "+1 Bear Claw", type: "M", rarity: "uncommon", weaponCategory: "martial"}),
	row("item", {name: "Silk Coat", type: "LA", rarity: "none", ...inRules({armorCategory: "silken"})}),
	row("item", {name: "Hive Smoker", type: "T", rarity: "none", ...inRules({toolCategory: "harvesting"})}),
	row("sense", {name: "Stonevision", entries: []}),
	row("language", {name: "Rockspeech"}),
];
const database = {getOwnRows: () => rows};

const race = {name: "Dwarf", source: "FBG", entries: []};
function edit (prop, ent, values) {
	const form = new Form(getType(prop).fields, ent);
	for (const [id, val] of Object.entries(values)) {
		assert.ok(id in form.values, `there is no field "${id}"`);
		form.values[id] = typeof val === "object" && !Array.isArray(val) ? {...form.values[id], ...val} : val;
	}
	const out = form.dump();
	const again = new Form(getType(prop).fields, out);
	for (const id of Object.keys(values)) assert.notEqual(again.values[id], CUSTOM, `${id} can be edited again`);
	assert.ok(isSame(again.dump({isWriteAll: true}), out), "storing it again changes nothing");
	return out;
}
const rulesOf = ent => ent.foundryFlags?.faleria;
const optionsOf = (prop, id) => getType(prop).fields.find(it => it.id === id).moreOptions(database);

test("weapons, tools, languages and armor of the custom books are options at once", () => {
	assert.deepEqual(optionsOf("race", "weaponProficiencies"), [["bear claw|fbg", "Bear Claw (FBG)"]], "without the magic ones");
	assert.deepEqual(optionsOf("race", "toolProficiencies"), [["hive smoker|fbg", "Hive Smoker (FBG)"]]);
	assert.deepEqual(optionsOf("race", "languageProficiencies"), [["rockspeech|fbg", "Rockspeech (FBG)"]]);
	assert.deepEqual(optionsOf("race", "armorProficiencies"), [["silken", "Silken armor"]]);
	assert.deepEqual(optionsOf("class", "weapons"), [["{@item bear claw|FBG|bear claws}", "Bear Claw (FBG)"]]);
	assert.deepEqual(optionsOf("class", "armor"), [["silken armor", "Silken armor"]]);
	assert.deepEqual(optionsOf("monster", "senses").slice(0, 2), [["stonevision 60 ft.", "Stonevision 60 ft."], ["stonevision 120 ft.", "Stonevision 120 ft."]]);
});

test("they follow when what they are about gets another name", () => {
	const ent = edit("race", race, {weaponProficiencies: ["simple", "bear claw|fbg"], picks: [{count: "1", from: ["language/rockspeech|fbg", "weapon/bear claw|fbg"], gives: "proficiency"}]});
	for (const it of getType("race").pointers(ent)) if (it.prop === "item" && it.name === "bear claw") it.move("Wolf Claw", "FBG");
	assert.deepEqual(ent.weaponProficiencies, [{"simple": true, "wolf claw|fbg": true}]);
	assert.deepEqual(rulesOf(ent).picks[0].from, ["language/rockspeech|fbg", "weapon/wolf claw|fbg"]);
	const cls = {name: "Hunter", source: "FBG", startingProficiencies: {weapons: ["simple", "{@item bear claw|FBG|bear claws}"]}};
	getType("class").pointers(cls).find(it => it.prop === "item").move("Wolf Claw", "LoV");
	assert.deepEqual(cls.startingProficiencies.weapons, ["simple", "{@item wolf claw|LoV|wolf claws}"]);
});

test("tools of choice from a category of Faleria are in the rules, as the books' format doesn't know them", () => {
	const ent = edit("race", race, {toolProficiencies: ["smith's tools", {anyCraftingTool: 2}]});
	assert.deepEqual([ent.toolProficiencies, rulesOf(ent)], [[{"smith's tools": true}], {toolProficiencies: [{anyCraftingTool: 2}]}]);
	assert.ok(!("foundryFlags" in edit("race", ent, {toolProficiencies: ["smith's tools"]})));
	assert.deepEqual(edit("class", {name: "A", source: "FBG"}, {tools: ["two harvesting tools of your choice"]}).startingProficiencies, {tools: ["two harvesting tools of your choice"]});
});

test("picks: anything together, by name or in words of your own, and expertise as the books have it", () => {
	const from = ["smith's tools", "Dwarvish", "tool/any", "Stone sense", "weapon/bear claw|fbg"];
	assert.deepEqual(rulesOf(edit("feat", {name: "Clan", source: "FBG"}, {picks: [{count: "", from, gives: "proficiency"}]})), {picks: [{count: 1, from: ["tool/smith's tools", "language/dwarvish", "tool/any", "other/Stone sense", "weapon/bear claw|fbg"]}]});
	const expertise = [{choose: {from: ["smith's tools", "history"], count: 1}}];
	const ent = {...race, ...inRules({expertise})};
	assert.deepEqual(new Form(getType("race").fields, ent).values.picks, [{count: "1", from: ["tool/smith's tools", "skill/history"], gives: "expertise"}]);
	assert.deepEqual(rulesOf(edit("race", ent, {picks: [{count: "2", from: ["skill/any", "tool/smith's tools"], gives: "expertise"}]})), {expertise: [{choose: {from: ["anySkill", "smith's tools"], count: 2}}]});
	assert.ok(!("foundryFlags" in edit("race", ent, {picks: []})));
	assert.ok(!("foundryFlags" in edit("race", race, {picks: [{count: "1", from: [], gives: "proficiency"}]})), "a line without anything to pick is nothing yet");
	assert.throws(() => edit("race", race, {picks: [{count: "1", from: ["language/any"], gives: "expertise"}]}), err => err instanceof FormError && /only for skills and tools/.test(err.message));
	for (const prop of ["subrace", "background", "class", "subclass", "optionalfeature"]) assert.ok(getType(prop).fields.some(it => it.id === "picks"), prop);
});

test("a larger bonus instead of +2/+1, and other senses", () => {
	const ent = edit("race", race, {statBonuses: {amount: "3", to: ["wis", "con"]}, senses: ["Stonevision 60 ft.", "tremorsense 30"]});
	assert.deepEqual(rulesOf(ent), {statBonuses: [{con: 3}, {wis: 3}], senses: [{stonevision: 60, tremorsense: 30}]});
	for (const [values, message] of [[{statBonuses: {amount: "3", to: []}}, /tick the stats/], [{senses: ["stonevision"]}, /needs a distance/]]) assert.throws(() => edit("race", race, values), err => err instanceof FormError && message.test(err.message));
});

const spell = values => ({what: "spells", spells: [], count: "1", spellLevel: 0, classes: [], from: "", how: "known", times: "1", at: "", ...values});

test("spells: with their level, how often, and the ability", () => {
	const spells = (rows, ability = ["cha"]) => edit("subrace", {name: "Fiendish", source: "FBG", raceName: "Tiefling", raceSource: "PHB"}, {additionalSpells: {ability, rows}}).additionalSpells;
	const tiefling = [{ability: "cha", known: {1: ["thaumaturgy#c"]}, innate: {3: {daily: {1: ["hellish rebuke#2"]}}, 5: {daily: {1: ["darkness"]}}}}];
	assert.deepEqual(spells([
		spell({spells: ["thaumaturgy#c"], from: "1"}),
		spell({spells: ["hellish rebuke"], from: "3", how: "daily", at: "2"}),
		spell({spells: ["darkness"], from: "5", how: "daily"}),
	]), tiefling, "as the official tiefling has them");
	assert.deepEqual(spells([
		spell({spells: ["light|phb#c", "mending|phb#c"]}),
		spell({spells: ["bane|phb", "bless|phb"], from: "3", how: "rest", times: "prof"}),
		spell({what: "choice", count: "2", spellLevel: 1, classes: ["Wizard", "Bard"], how: "prepared"}),
		spell({spells: ["alarm|phb"], how: "ritual"}),
		spell({}),
	], ["int", "wis"]), [{
		ability: {choose: ["int", "wis"]},
		known: {_: ["light|phb#c", "mending|phb#c"]},
		innate: {3: {rest: {pbe: ["bane|phb", "bless|phb"]}}, _: {ritual: ["alarm|phb"]}},
		prepared: {_: [{choose: "level=1|class=Wizard;Bard", count: 2}]},
	}]);
	assert.equal(spells([]), undefined);
	const checkMistake = (row, message) => assert.throws(() => spells([spell({spells: ["bane|phb"], ...row})]), err => err instanceof FormError && message.test(err.message));
	checkMistake({from: "25"}, /from 1 to 20/);
	checkMistake({how: "daily", times: "often"}, /must be a number/);
	checkMistake({how: "will", at: "12"}, /from 1 to 9/);
});

test("spells of official races: most can be edited, and what can't is kept", async () => {
	const {readJson} = await import("./site.mjs");
	const {race: races, subrace} = readJson("data/races.json");
	const all = [...races, ...subrace].filter(it => it.additionalSpells);
	const {read} = getType("race").fields.find(it => it.id === "additionalSpells");
	const count = all.filter(it => read(it) !== CUSTOM).length;
	assert.ok(count / all.length > 0.6, `${count} of ${all.length}`);
	const [{additionalSpells}] = [structuredClone(all.find(it => it.name === "Tiefling" && it.source === "PHB"))];
	const ent = {...race, additionalSpells: [{...additionalSpells[0], prepared: {1: ["my spell|fbg#c"]}}]};
	getType("race").pointers(ent).find(it => it.prop === "spell").move("Your Spell", "FBG");
	assert.deepEqual(ent.additionalSpells[0].prepared, {1: ["your spell|fbg#c"]});
});

test("items: ammunition, types of damage and categories", () => {
	const weapon = {name: "Hook", source: "FBG", type: "R", rarity: "none", weaponCategory: "martial", dmg1: "1d8", dmgType: "S"};
	const out = edit("item", weapon, {ammoType: "Pellet", damageTypes: ["B"]});
	assert.deepEqual([out.ammoType, rulesOf(out)], ["pellet", {damageTypes: ["B"]}]);
	assert.deepEqual(rulesOf(edit("item", {...weapon, type: "LA"}, {armorCategory: "Mail"})), {armorCategory: "mail"});
	assert.deepEqual(rulesOf(edit("item", {name: "Smoker", source: "FBG", type: "T"}, {toolCategory: "harvesting"})), {toolCategory: "harvesting"});
});
