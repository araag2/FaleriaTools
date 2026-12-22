import assert from "node:assert/strict";
import {test} from "node:test";
import {FormError} from "../editor/fields.js";
import {Library} from "../editor/books.js";

/** Books kept in memory instead of on disk. */
async function pMakeLibrary (books) {
	const files = {"homebrew/index.json": {toImport: [...Object.keys(books).map(id => `${id}.json`), "Missing.json"]}};
	for (const [id, data] of Object.entries(books)) files[`homebrew/${id}.json`] = {_meta: {sources: [{json: id, full: `Book ${id}`}]}, ...data};
	const store = {
		saves: 0,
		pLoad: async path => {
			if (!files[path]) throw new Error(`Can't read ${path}.`);
			return {data: structuredClone(files[path]), version: "1"};
		},
		pSave: async (path, data) => {
			files[path] = structuredClone(data);
			return `v${++store.saves}`;
		},
	};
	const {library, errors} = await Library.pLoad({store, now: () => 1800000000000});
	return {library, errors, files, store, a: library.books[0], b: library.books[1]};
}

const monster = (name, source, extra) => ({name, source, ...extra});
const pNever = () => assert.fail("nothing to ask");

test("books load, and unreadable ones are reported", async () => {
	const {library, errors, a} = await pMakeLibrary({A: {monster: [monster("Ogre", "A")]}, B: {}});
	assert.deepEqual(library.books.map(it => it.name), ["Book A", "Book B"]);
	assert.deepEqual(errors, ["Can't read homebrew/Missing.json."]);
	assert.deepEqual(a.props, ["monster"]);
	assert.equal(a.find("monster", "OGRE"), 0);
	assert.equal(a.uniqueName("monster", "Ogre"), "Ogre 2");
});

test("add, duplicate and remove", async () => {
	const {library, files, a} = await pMakeLibrary({A: {}});
	await library.pAdd(a, "monster", monster("Ogre", "A"));
	assert.equal(await library.pDuplicate(a, "monster", 0), 1);
	assert.deepEqual(files["homebrew/A.json"].monster.map(it => it.name), ["Ogre", "Ogre (copy)"]);
	assert.equal(files["homebrew/A.json"]._meta.dateLastModified, 1800000000);
	await library.pRemove(a, "monster", 1);
	await library.pRemove(a, "monster", 0);
	assert.ok(!("monster" in files["homebrew/A.json"]));
});

test("renaming a creature takes the ones based on it along, in every book", async () => {
	const {library, files, a, store} = await pMakeLibrary({
		A: {monster: [monster("Ogre", "A"), monster("Big Ogre", "A", {_copy: {name: "Ogre", source: "A"}})]},
		B: {monster: [monster("Far Ogre", "B", {_copy: {name: "ogre", source: "a"}}), monster("Other", "B", {_copy: {name: "Ogre", source: "MM"}})]},
	});
	const {moved} = await library.pSaveEntry(a, "monster", 0, monster(" Troll ", "A"), pNever);
	assert.equal(moved, 2);
	assert.equal(store.saves, 3);
	assert.deepEqual(files["homebrew/A.json"].monster.map(it => it._copy?.name), [undefined, "Troll"]);
	assert.deepEqual(files["homebrew/B.json"].monster.map(it => it._copy.name), ["Troll", "Ogre"]);
	// The site needs to know which books the bases come from
	assert.deepEqual(files["homebrew/A.json"]._meta.internalCopies, ["monster"]);
	assert.deepEqual(files["homebrew/B.json"]._meta.dependencies, {monster: ["A", "MM"]});
});

test("names must be unique, and another source has to be confirmed", async () => {
	const {library, a, store} = await pMakeLibrary({A: {monster: [monster("Ogre", "A"), monster("Troll", "A")]}});
	await assert.rejects(library.pSaveEntry(a, "monster", 0, monster("troll", "A"), pNever), FormError);
	await assert.rejects(library.pSaveEntry(a, "monster", 0, monster(" ", "A"), pNever), FormError);
	assert.equal(await library.pSaveEntry(a, "monster", 0, monster("Ogre", "MM"), async () => false), null);
	assert.equal(store.saves, 0);
	assert.ok(await library.pSaveEntry(a, "monster", 0, monster("Ogre", "MM"), async () => true));
});

test("a change that can't be saved doesn't count", async () => {
	const {library, a, store} = await pMakeLibrary({A: {monster: [monster("Ogre", "A")]}});
	store.pSave = async () => { throw new Error("disk full"); };
	await assert.rejects(library.pSaveEntry(a, "monster", 0, monster("Troll", "A"), pNever), /disk full/);
	assert.equal(a.data.monster[0].name, "Ogre");
});
