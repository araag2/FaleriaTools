import assert from "node:assert/strict";
import fs from "node:fs";
import {test} from "node:test";
import {CUSTOM, Form, FormError, isSame, newBlock, setBlockName, setBlockText} from "../editor/fields.js";
import {allTypes, getType} from "../editor/types/index.js";
import {entriesToText, renameIn, textToEntries, withoutTags} from "../shared/text.js";
import {readJson} from "./site.mjs";

const creature = getType("monster");
const {fields} = creature;
const base = await creature.pCreate({id: "Test"});
const newCreature = extra => ({...structuredClone(base), ...extra});

/** The entry after changing some values in the form. Groups can be given in part. */
function edit (ent, values) {
	const form = new Form(fields, ent);
	for (const [id, val] of Object.entries(values)) form.values[id] = typeof val === "object" && val && !Array.isArray(val) ? {...form.values[id], ...val} : val;
	return form.dump();
}

const FILES = fs.globSync(["data/**/*.json", "homebrew/*.json"], {exclude: ["data/generated/**", "data/adventure/**", "data/book/**"]}).map(readJson);

/** Every entry of a type, official and custom, as the editor shows it. */
const entriesOf = ({prop, parts}) => FILES.flatMap(data => parts ? parts.join(data[prop] ?? [], data[parts.prop] ?? []) : data[prop] ?? []);

for (const type of allTypes().filter(it => it.fields.length)) {
	const {plural, fields: typeFields} = type;
	test(`${plural}: every entry goes through the form unchanged`, () => {
		let count = 0;
		for (const ent of entriesOf(type)) {
			const form = new Form(typeFields, ent);
			assert.equal(JSON.stringify(form.dump()), JSON.stringify(ent));
			// Writing every value back, as if each had been edited, must make no difference either
			assert.ok(isSame(form.dump({isWriteAll: true}), ent), `${ent.name} (${ent.source})`);
			count++;
		}
		assert.ok(count > 0);
	});
}

test("text and entries", () => {
	const txt = "One paragraph.\n\n- a\n- b\n\n![Cap](homebrew/images/a.png)\n\n## Head\n\nInside\n\n- c";
	const entries = ["One paragraph.", {type: "list", items: ["a", "b"]}, {type: "image", href: {type: "external", url: "homebrew/images/a.png"}, title: "Cap"}, {type: "entries", name: "Head", entries: ["Inside", {type: "list", items: ["c"]}]}];
	assert.deepEqual(textToEntries(txt), entries);
	assert.equal(entriesToText(entries), txt);
	assert.deepEqual(textToEntries("Wrapped\nline\n\n- an item\n  goes on"), ["Wrapped line", {type: "list", items: ["an item goes on"]}]);
	assert.deepEqual(textToEntries("  "), []);
	assert.equal(entriesToText([{type: "table"}]), null);
	assert.equal(entriesToText([{type: "entries", name: "A", entries: ["x"]}, "Text after a section"]), "## A\n\nx\n\n---\n\nText after a section");
});

test("text without tags", () => {
	assert.equal(withoutTags("{@atk mw} {@hit 5} to hit. {@h}7 ({@damage 2d6}) damage, see {@spell fire bolt|phb|fiery bolt}. {@recharge 5}"), "Melee attack: +5 to hit. Hit: 7 (2d6) damage, see fiery bolt. (Recharge 5–6)");
});

test("creature: values", () => {
	const base = newCreature();
	assert.deepEqual(edit(base, {size: ["L"]}).size, ["L"]);
	assert.deepEqual(edit(base, {type: {type: "Fey", tags: ["elf", "shapechanger"]}}).type, {type: "fey", tags: ["elf", "shapechanger"]});
	assert.deepEqual(edit(base, {cr: {cr: "16", lair: "18"}}).cr, {cr: "16", lair: "18"});
	assert.ok(!("cr" in edit(base, {cr: {cr: ""}})));
	assert.deepEqual(edit(base, {ac: {ac: "15", from: ["natural armor", "{@item shield|phb}"]}}).ac, [{ac: 15, from: ["natural armor", "{@item shield|phb}"]}]);
	assert.deepEqual(edit(base, {hp: {average: "", formula: "", special: "5 per level"}}).hp, {special: "5 per level"});
	assert.deepEqual(edit(base, {speed: {fly: "60 ft. (hover)", hover: true}}).speed, {walk: 30, fly: {number: 60, condition: "(hover)"}, canHover: true});
	assert.deepEqual(edit(base, {save: {dex: "+4"}}).save, {dex: "+4"});
	assert.deepEqual(edit(base, {skill: [{name: "perception", bonus: "+5"}, {name: "Sleight of Hand", bonus: "6"}]}).skill, {perception: "+5", "sleight of hand": "+6"});
	assert.deepEqual(edit(base, {environment: {terrains: ["forest"], planes: ["Feywild"]}}).environment, ["forest", "planar, feywild"]);
	assert.ok(!("languages" in edit(base, {languages: []})));
});

test("creature: values that aren't in the dropdowns", () => {
	const custom = {type: "Titanspawn", cr: "35", alignment: [{special: "as its master"}]};
	assert.deepEqual(edit(newCreature(), {type: {type: "Titanspawn"}, cr: {cr: "35"}, alignment: "as its master"}), {...newCreature(), ...custom});
	const {values} = new Form(fields, newCreature(custom));
	assert.deepEqual([values.type.type, values.cr.cr, values.alignment], ["Titanspawn", "35", "as its master"]);
	// Typing a label by hand is the same as picking it
	assert.deepEqual(edit(newCreature(), {alignment: "chaotic EVIL"}).alignment, ["C", "E"]);
	// Values that aren't text, such as conditional immunities, are kept next to new ones
	const conditional = {immune: ["fire"], note: "while raging", cond: true};
	assert.deepEqual(edit(newCreature({immune: [conditional]}), {immune: [conditional, "cold", "gravity"]}).immune, [conditional, "cold", "gravity"]);
});

test("creature: a picked skill gets the bonus of a proficient creature", () => {
	const {makeItem} = fields.find(it => it.id === "skill");
	const {values} = new Form(fields, newCreature({dex: 18, cr: "9"}));
	assert.deepEqual(makeItem("stealth", values), {name: "stealth", bonus: "+8"});
	assert.equal(makeItem("arcana", {...values, int: "6", cr: {cr: "1/4"}}).bonus, "+0");
});

test("creature: non-magical resistance", () => {
	const nonmagical = {resist: ["bludgeoning", "piercing", "slashing"], note: "from non-magical weapons", cond: true};
	assert.deepEqual(edit(newCreature(), {resist: {items: ["fire"], nonmagical: true}}).resist, ["fire", nonmagical]);
	// Not listed twice if it was also typed by hand
	assert.deepEqual(edit(newCreature(), {resist: {items: ["acid", "bludgeoning", "piercing and slashing from non-magical weapons", "cold"], nonmagical: true}}).resist, ["acid", "cold", nonmagical]);
	assert.deepEqual(edit(newCreature(), {resist: {items: ["bludgeoning", "fire"], nonmagical: true}}).resist, ["bludgeoning", "fire", nonmagical]);
	// An official wording is recognised, and kept
	const official = {...nonmagical, note: "from nonmagical attacks"};
	const ent = newCreature({resist: [official, "cold"]});
	assert.deepEqual(new Form(fields, ent).values.resist, {items: ["cold"], nonmagical: true});
	assert.deepEqual(edit(ent, {resist: {items: ["cold", "fire"]}}).resist, ["cold", "fire", official]);
	assert.ok(!("resist" in edit(ent, {resist: {items: [], nonmagical: false}})));
});

test("creature: tokens", () => {
	const own = {tokenHref: {type: "external", url: "homebrew/images/a.png"}};
	assert.deepEqual(edit(newCreature(), {token: {url: "homebrew/images/a.png"}}).tokenHref, own.tokenHref);
	assert.ok(!("tokenHref" in edit(newCreature(own), {token: {url: ""}})));
	const shown = newCreature({token: {name: "Ogre", source: "MM"}});
	assert.deepEqual(new Form(fields, shown).values.token, {url: "", from: "Ogre (MM)"});
	const form = new Form(fields, shown);
	form.values.token = {url: ""}; // "Remove"
	assert.ok(!("token" in form.dump()));
});

test("creature: blocks of text", () => {
	const form = new Form(fields, newCreature());
	const block = newBlock();
	setBlockName(block, " Kick ");
	setBlockText(block, "Kicks.\n\n- hard");
	form.values.action.push(block);
	assert.deepEqual(form.dump().action[1], {name: "Kick", entries: ["Kicks.", {type: "list", items: ["hard"]}]});
	form.values.action = [];
	assert.deepEqual(form.dump().action, []); // for a copy, this is what removes the base's actions
});

test("creature: what the form can't show is kept", () => {
	const ent = newCreature({ac: [12, {ac: 15, condition: "with mage armor"}], trait: "odd", other: {a: 1}});
	const form = new Form(fields, ent);
	assert.equal(form.values.ac, CUSTOM);
	assert.equal(form.values.trait, CUSTOM);
	form.values.name = "Renamed";
	assert.deepEqual(form.dump(), {...ent, name: "Renamed"});
});

test("creature: mistakes are explained", () => {
	const mistakes = [
		[{name: " "}, /name can't be empty/],
		[{str: "x"}, /"STR" must be a whole number/],
		[{str: "1.5"}, /whole number/],
		[{ac: {ac: ""}}, /"Armor Class" is required/],
		[{hp: {special: "x"}}, /not both/],
		[{speed: {walk: "fast"}}, /Walk speed must be a number/],
		[{save: {dex: "4"}}, /DEX save must look like/],
		[{skill: [{name: "perception", bonus: "x"}]}, /needs a bonus like/],
		[{cr: {cr: "", lair: "3"}}, /needs a challenge rating too/],
		[{type: {type: " "}}, /needs a type/],
	];
	for (const [values, message] of mistakes) assert.throws(() => edit(newCreature(), values), err => err instanceof FormError && message.test(err.message));
});

test("text after a heading belongs to the introduction, and what follows with a name is a feature", () => {
	const named = name => ({type: "entries", name, entries: [`About ${name}.`]});
	const ent = {name: "Sailor", source: "Own", entries: ["Hello.", named("Life"), "After.", named("Feature: Ship"), named("Feature: Crew")]};
	const form = new Form(getType("background").fields, ent);
	assert.equal(form.values.intro, "Hello.\n\n## Life\n\nAbout Life.\n\n---\n\nAfter.");
	assert.deepEqual(form.values.traits, ent.entries.slice(3));
	form.values.intro += "\n\nMore.";
	form.values.traits = form.values.traits.slice(1);
	assert.deepEqual(form.dump().entries, ["Hello.", named("Life"), "After.", "More.", named("Feature: Crew")]);
});

test("a section can be taken from another entry", () => {
	const {sections} = getType("monster");
	const {fields: abilities} = sections.find(it => it.title === "Abilities");
	const form = new Form(fields, newCreature({str: 8, save: {str: "+1"}}));
	form.values.name = "Renamed";
	const {name, str, dex, save, int} = form.dumpWith(abilities, {...newCreature(), name: "Other", str: 25, int: 3, save: null});
	assert.deepEqual([name, str, dex, int, save], ["Renamed", 25, 12, 3, undefined]);
});

test("a copy of an official creature is one of the book's own", () => {
	const {toOwn} = getType("monster");
	const ent = newCreature({name: "Ogre", source: "MM", page: 237, srd: true, hasToken: true, hasFluff: true});
	assert.deepEqual(toOwn(ent, "Own"), {...newCreature({name: "Ogre", source: "Own"}), token: {name: "Ogre", source: "MM"}});
	const own = newCreature({source: "Own", token: {name: "Troll", source: "MM"}});
	assert.deepEqual(toOwn(own, "Other"), {...own, source: "Other"});
});

test("copied text can use the new creature's name", () => {
	const {getCallNames} = getType("monster");
	const goblin = {name: "Goblin Boss", trait: [{name: "Cunning", entries: ["The goblin boss hides. If the goblin is seen, {@creature goblin|mm} allies flee from the Goblin."]}]};
	assert.deepEqual(getCallNames(goblin), ["the goblin boss", "the boss"]);
	const named = {name: "Strahd von Zarovich", isNamedCreature: true};
	assert.equal(getCallNames(named)[0], "Strahd");
	assert.equal(getCallNames({name: "Kel'Itrix, the Lost", trait: [{name: "x", entries: ["Kel'Itrix rises."]}]})[0], "Kel'Itrix");
	assert.deepEqual(renameIn(["The mage casts it. See {@creature the mage|mm}, or ask the mage: the mage's staff, the mages."], ["the mage"], "the ogre"), ["The ogre casts it. See {@creature the mage|mm}, or ask the ogre: the ogre's staff, the mages."]);
});
