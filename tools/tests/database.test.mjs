import assert from "node:assert/strict";
import {test} from "node:test";
import {Database, findRows} from "../editor/database.js";
import {Form} from "../editor/fields.js";
import {Library} from "../editor/books.js";
import {allTypes, getType} from "../editor/types/index.js";
import {readJson, site} from "./site.mjs";

const OWN = {
	_meta: {sources: [{json: "Own", full: "My Book", abbreviation: "MB", color: "ff0000"}]},
	monster: [
		{name: "Goblin King", source: "Own", languages: ["Goblin", "Faleric"], action: [{name: "Order", entries: ["Orders."]}]},
		{name: "Big Goblin", source: "Own", _copy: {name: "Goblin", source: "MM"}},
	],
	condition: [{name: "Dazed", source: "Own", entries: ["No reactions."]}, {name: "Prone", source: "Own", entries: ["Our own rules."]}],
};
const files = {"homebrew/index.json": {toImport: ["Own.json"]}, "homebrew/Own.json": OWN};
const store = {pLoad: async path => ({data: files[path] ?? readJson(path), version: "1"})};
const {library} = await Library.pLoad({store});
const database = new Database(library, Promise.resolve(site), {store});

test("every type with a place in data/ has official entries", async () => {
	for (const type of allTypes().filter(it => it.files || it.index)) {
		const rows = await database.pGetRows([type.prop]);
		assert.ok(rows.some(it => !it.book), type.plural);
	}
});

test("conditions of your own can be picked wherever there is a list of them", () => {
	for (const [prop, id] of [["spell", "conditionInflict"], ["monster", "conditionImmune"], ["item", "conditionImmune"]]) {
		const {moreOptions} = getType(prop).fields.find(it => it.id === id);
		assert.deepEqual(moreOptions(database), [["dazed", "Dazed (Own)"]], `${prop}: once each, stored as the site does`);
	}
});

test("searching all books: own entries and the best matches first", async () => {
	const rows = await database.pGetRows(["monster", "spell"]);
	assert.ok(rows.length > 5000);
	const names = search => findRows(rows, search).map(it => `${it.name}|${it.source}`);
	assert.equal(names("goblin")[0], "Goblin King|Own"); // starts with it, and is one of your own
	assert.ok(names("goblin").indexOf("Goblin|MM") < names("goblin").indexOf("Hobgoblin|MM"));
	assert.deepEqual(names("fireball phb").slice(0, 2), ["Fireball|PHB", "Fireball|XPHB"]); // a search can name the book too
	assert.deepEqual(names("no such thing"), []);
});

test("finding one entry, custom or official", async () => {
	assert.equal(await database.pFind("monster", "goblin king", "own"), library.books[0].data.monster[0]);
	assert.equal((await database.pFind("monster", "OGRE", "mm")).name, "Ogre");
	assert.equal(await database.pFind("monster", "Ogre", "Nowhere"), undefined);
	assert.ok((await database.pResolve("monster", library.books[0].data.monster[1])).hp);
});

test("blocks to insert: each one once, with those of copies", async () => {
	const all = await database.pGetBlocks([getType("monster")]);
	assert.ok(all.length > 5000);
	assert.equal(new Set(all.map(it => `${it.id} ${JSON.stringify(it.block)}`)).size, all.length);
	assert.equal(all.find(it => it.block.name === "Order").row.name, "Goblin King");
	assert.ok(all.some(it => it.others > 10));
	assert.ok(all.every(it => it.id !== "spellcasting"));
});

test("values used in the custom books are suggested", () => {
	assert.deepEqual(database.getUsed("monster", ent => ent.languages), ["Faleric", "Goblin"]);
});

test("official entries come with what is kept in other files", async () => {
	const rows = await database.pGetRows(["spell", "monster", "subclass"]);
	const pGetFull = (prop, name, source) => database.pGetFull(rows.find(it => it.type.prop === prop && it.ent.name === name && it.source === source));
	const {classes} = await pGetFull("spell", "Fireball", "PHB");
	assert.ok(classes.fromClassList.some(it => it.name === "Wizard" && it.source === "PHB"));
	assert.ok(classes.fromSubclass.some(it => it.subclass.shortName === "Light"));
	assert.ok((await pGetFull("monster", "Goblin", "MM")).fluff.entries.length);
});

test("an official entry of any type can be opened, copied and shown", async () => {
	for (const type of allTypes().filter(it => it.files || it.index)) {
		const rows = (await database.pGetRows([type.prop])).filter(it => !it.book);
		// Those with the most in them, and those based on another one
		const some = [...rows.toSorted((a, b) => Object.keys(b.ent).length - Object.keys(a.ent).length).slice(0, 5), ...rows.filter(it => it.ent._copy).slice(0, 5)];
		for (const row of some) {
			const full = await database.pGetFull(row);
			assert.ok(!full._copy, `${row.name} (${row.source})`);
			const own = library.books[0].withUniqueName(type.prop, type.toOwn(full, "Own"));
			assert.equal(own.source, "Own");
			if (type.fields.length) new Form(type.fields, own).dump({isWriteAll: true});
			await type.pGetPreview?.(own, database);
		}
	}
});

test("links to entries", async () => {
	const rows = await database.pGetRows(["spell", "monster", "condition"]);
	const link = (name, source, text) => database.getLink(rows.find(it => it.ent.name === name && it.source === source), text);
	assert.equal(link("Fireball", "PHB"), "{@spell Fireball}");
	assert.equal(link("Fireball", "PHB", "fireball"), "{@spell fireball}");
	assert.equal(link("Fireball", "XPHB", "a ball of fire"), "{@spell Fireball|XPHB|a ball of fire}");
	assert.equal(link("Ogre", "MM", "ogres"), "{@creature Ogre||ogres}");
	assert.equal(link("Goblin King", "Own"), "{@creature Goblin King|Own}");
	assert.equal(link("Prone", "XPHB", "prone"), "{@condition prone|XPHB}");
});

test("every official book is listed, by kind", async () => {
	const books = new Map((await database.pGetOfficialBooks()).map(it => [it.id, it]));
	assert.deepEqual([...books.keys()].sort(), (await database.pGetOfficialIds()).sort());
	for (const [id, kind] of [["PHB", "Core rules"], ["XGE", "Supplements"], ["ERLW", "Settings"], ["CoS", "Adventures"], ["TftYP", "Adventures"], ["Screen", "Other"]]) assert.equal(books.get(id).kind, kind, id);
	assert.equal(books.get("XGE").published.slice(0, 4), "2017");
});
