import assert from "node:assert/strict";
import {test} from "node:test";
import {Database} from "../editor/database.js";
import {Entry} from "../editor/entry.js";
import {Library} from "../editor/books.js";
import {getType} from "../editor/types/index.js";
import {readJson, site} from "./site.mjs";

/** An entry of a book in memory, opened the way the window does it, and what saving it stores. */
async function pOpen (prop, ent) {
	const files = {"homebrew/index.json": {toImport: ["A.json"]}, "homebrew/A.json": {_meta: {sources: [{json: "A", full: "Book A"}]}}};
	const store = {
		pLoad: async path => ({data: structuredClone(files[path] ?? readJson(path)), version: "1"}),
		pSave: async (path, data) => { files[path] = structuredClone(data); return "2"; },
	};
	const {library} = await Library.pLoad({store});
	const [book] = library.books;
	const type = getType(prop);
	const index = await library.pAdd(book, prop, ent);
	const database = new Database(library, Promise.resolve(site), {store});
	const entry = await Entry.pOpen(database, {type, book, index, ent: book.getEntry(type, index)});
	return {entry, book, pSave: () => entry.pSave(async it => (await library.pSaveEntry(book, prop, index, it, () => assert.fail("nothing to ask"))).ent)};
}

const newClass = async () => ({...await getType("class").pCreate({id: "A"}), name: "Sage"});

test("a saved entry has no changes, also when more than what was typed is stored", async () => {
	for (const [prop, ent] of [["class", await newClass()], ["item", {name: "Rope", source: "A", rarity: "none"}], ["monster", {name: "Pony", source: "A", _copy: {name: "Warhorse", source: "MM"}}]]) {
		const {entry, pSave} = await pOpen(prop, ent);
		assert.equal(await entry.pIsChanged(), false);
		entry.form.values.name = " Renamed ";
		if (prop === "class") entry.form.values._features.push({name: "Notes", level: 2, entries: ["Write."]});
		assert.equal(await entry.pIsChanged(), true);
		const saved = await pSave();
		assert.equal(saved.name, "Renamed");
		assert.equal(await entry.pIsChanged(), false, prop);
		// Back to how it was before saving: that is a change now
		entry.form.values.name = ent.name;
		assert.equal(await entry.pIsChanged(), true);
		assert.equal((await pSave()).name, ent.name);
	}
});

test("a class can be saved again and again under other names", async () => {
	const {entry, book, pSave} = await pOpen("class", await newClass());
	for (const name of ["Scribe", "Scholar"]) {
		entry.form.values.name = name;
		await pSave();
	}
	entry.form.values.name = "Author";
	entry.form.values._features = [{name: "Notes", level: 2, entries: ["Write."]}];
	await pSave();
	assert.deepEqual(book.data.class[0].classFeatures, ["Notes|Author|A|2"]);
	assert.deepEqual(book.data.classFeature.map(it => [it.name, it.className]), [["Notes", "Author"]]);
	assert.equal(await entry.pIsChanged(), false);
});

test("what is typed while saving isn't lost", async () => {
	const {entry} = await pOpen("item", {name: "Rope", source: "A", rarity: "none"});
	entry.form.values.name = "Long rope";
	await entry.pSave(async ent => {
		entry.form.values.weight = "5";
		return ent;
	});
	assert.equal(await entry.pIsChanged(), true);
	assert.deepEqual(await entry.pGetStored(), {name: "Long rope", source: "A", rarity: "none", weight: 5});
});

test("the same as JSON", async () => {
	const {entry, pSave} = await pOpen("class", await newClass());
	await entry.pSwitchJson();
	assert.equal(await entry.pIsChanged(), false);
	entry.json = JSON.stringify({...JSON.parse(entry.json), name: "Scribe", _features: [{name: "Notes", level: 2, entries: ["Write."]}]});
	await pSave();
	assert.equal(await entry.pIsChanged(), false);
	await entry.pSwitchJson();
	assert.equal(entry.isJson, false);
	assert.equal(await entry.pIsChanged(), false);
	assert.deepEqual(entry.form.values._features.map(it => it.name), ["Notes"]);
});
