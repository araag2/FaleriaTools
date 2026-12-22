import assert from "node:assert/strict";
import fs from "node:fs";
import {test} from "node:test";
import {CUSTOM, Form, FormError, isSame, newBlock, setBlockName, setBlockText} from "../editor/fields.js";
import {allTypes, getType} from "../editor/types/index.js";
import {entriesToText, textToEntries} from "../editor/text.js";
import {readJson} from "./site.mjs";

const {fields, create} = getType("monster");
const newCreature = extra => ({...create("Test"), ...extra});

/** The entry after changing some values in the form. Groups can be given in part. */
function edit (ent, values) {
	const form = new Form(fields, ent);
	for (const [id, val] of Object.entries(values)) form.values[id] = typeof val === "object" && val && !Array.isArray(val) ? {...form.values[id], ...val} : val;
	return form.dump();
}

/** Every entry of a type, official and custom. */
function* entriesOf (prop) {
	const files = fs.globSync(["data/**/*.json", "homebrew/*.json"], {exclude: ["data/generated/**", "data/adventure/**", "data/book/**"]});
	for (const file of files) for (const ent of readJson(file)[prop] ?? []) yield ent;
}

for (const {prop, plural, fields: typeFields} of allTypes().filter(it => it.fields.length)) {
	test(`${plural}: every entry goes through the form unchanged`, () => {
		let count = 0;
		for (const ent of entriesOf(prop)) {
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
	assert.equal(entriesToText([{type: "entries", name: "A", entries: ["x"]}, "Text after a section"]), null);
});

test("creature: values", () => {
	const base = newCreature();
	assert.deepEqual(edit(base, {size: "L"}).size, ["L"]);
	assert.deepEqual(edit(base, {type: {type: "fey", tags: "elf, shapechanger"}}).type, {type: "fey", tags: ["elf", "shapechanger"]});
	assert.deepEqual(edit(base, {cr: {cr: "16", lair: "18"}}).cr, {cr: "16", lair: "18"});
	assert.ok(!("cr" in edit(base, {cr: {cr: null}})));
	assert.deepEqual(edit(base, {ac: {ac: "15", from: "natural armor, {@item shield|phb}"}}).ac, [{ac: 15, from: ["natural armor", "{@item shield|phb}"]}]);
	assert.deepEqual(edit(base, {hp: {average: "", formula: "", special: "5 per level"}}).hp, {special: "5 per level"});
	assert.deepEqual(edit(base, {speed: {fly: "60 ft. (hover)", hover: true}}).speed, {walk: 30, fly: {number: 60, condition: "(hover)"}, canHover: true});
	assert.deepEqual(edit(base, {save: {dex: "+4"}}).save, {dex: "+4"});
	assert.deepEqual(edit(base, {skill: "perception +5, Sleight of Hand +6"}).skill, {perception: "+5", "sleight of hand": "+6"});
	assert.deepEqual(edit(base, {environment: {terrains: ["forest"], planes: "Feywild"}}).environment, ["forest", "planar, feywild"]);
	assert.ok(!("languages" in edit(base, {languages: ""})));
});

test("creature: non-magical resistance", () => {
	const nonmagical = {resist: ["bludgeoning", "piercing", "slashing"], note: "from non-magical weapons", cond: true};
	assert.deepEqual(edit(newCreature(), {resist: {text: "fire", nonmagical: true}}).resist, ["fire", nonmagical]);
	// Not listed twice if it was also typed by hand
	assert.deepEqual(edit(newCreature(), {resist: {text: "acid, bludgeoning, piercing and slashing from non-magical weapons", nonmagical: true}}).resist, ["acid", nonmagical]);
	// An official wording is recognised, and kept
	const official = {...nonmagical, note: "from nonmagical attacks"};
	const ent = newCreature({resist: [official, "cold"]});
	assert.deepEqual(new Form(fields, ent).values.resist, {text: "cold", nonmagical: true});
	assert.deepEqual(edit(ent, {resist: {text: "cold, fire"}}).resist, ["cold", "fire", official]);
	assert.ok(!("resist" in edit(ent, {resist: {text: "", nonmagical: false}})));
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
		[{skill: "perception"}, /should look like/],
		[{cr: {cr: null, lair: "3"}}, /needs a normal CR/],
	];
	for (const [values, message] of mistakes) assert.throws(() => edit(newCreature(), values), err => err instanceof FormError && message.test(err.message));
});
