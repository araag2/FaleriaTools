import assert from "node:assert/strict";
import {test} from "node:test";
import {FormError} from "../editor/fields.js";
import {Library} from "../editor/books.js";
import {getType} from "../editor/types/index.js";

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
	assert.equal(a.find("monster", {name: "OGRE"}), 0);
	assert.deepEqual(a.withUniqueName("monster", {name: "Ogre", hp: 1}), {name: "Ogre 2", hp: 1});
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
	assert.equal(store.saves, 2);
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

const makeClassBook = () => ({
	class: [{name: "Sage", source: "A", classFeatures: ["Books|Sage|A|1", {classFeature: "Path|Sage|A|3", gainSubclassFeature: true}]}],
	classFeature: [
		{name: "Books", className: "Sage", classSource: "A", source: "A", level: 1, entries: ["Read."]},
		{name: "Path", className: "Sage", classSource: "A", source: "A", level: 3, entries: ["Choose."]},
		{name: "Lost", className: "Gone", classSource: "A", source: "A", level: 1, entries: ["Its class isn't here."]},
	],
	subclass: [{name: "Path of Ink", shortName: "Ink", source: "A", className: "Sage", classSource: "A", subclassFeatures: ["Ink|Sage|A|Ink|A|3"]}],
	subclassFeature: [{name: "Ink", className: "Sage", classSource: "A", subclassShortName: "Ink", subclassSource: "A", source: "A", level: 3, entries: ["Write."]}],
	spell: [{name: "Blot", source: "A", classes: {fromClassList: [{name: "Sage", source: "A"}, {name: "Wizard", source: "PHB"}]}}],
});
const [cls, subclass, itemProperty] = ["class", "subclass", "itemProperty"].map(getType);

test("a class comes with its features, and only those of others are listed by themselves", async () => {
	const {a} = await pMakeLibrary({A: makeClassBook()});
	assert.deepEqual(a.getEntry(cls, 0)._features.map(it => it.name), ["Books", "Path"]);
	assert.deepEqual(a.getEntries(getType("classFeature")).map(({ent, index}) => [ent.name, index]), [["Lost", 2]]);
	assert.deepEqual(a.getEntries(getType("subclassFeature")), []);
});

test("a new name of a class reaches its features, subclasses and spells", async () => {
	const {library, files, a, store} = await pMakeLibrary({A: makeClassBook(), B: {spell: [{name: "Smudge", source: "B", classes: {fromClassList: [{name: "Sage", source: "A"}]}}]}});
	const {ent, moved} = await library.pSaveEntry(a, "class", 0, {...a.getEntry(cls, 0), name: "Scribe"}, pNever);
	assert.equal(moved, 3);
	assert.equal(store.saves, 2);
	assert.equal(ent._features.length, 2);
	const {class: [stored], classFeature, subclass: [sub], subclassFeature, spell} = files["homebrew/A.json"];
	assert.deepEqual(stored.classFeatures, ["Books|Scribe|A|1", {classFeature: "Path|Scribe|A|3", gainSubclassFeature: true}]);
	assert.deepEqual(classFeature.map(it => it.className), ["Gone", "Scribe", "Scribe"]);
	assert.equal(sub.className, "Scribe");
	assert.deepEqual(sub.subclassFeatures, ["Ink|Scribe|A|Ink|A|3"]);
	assert.deepEqual(subclassFeature.map(it => it.className), ["Scribe"]);
	assert.deepEqual(spell[0].classes.fromClassList.map(it => it.name), ["Scribe", "Wizard"]);
	assert.equal(files["homebrew/B.json"].spell[0].classes.fromClassList[0].name, "Scribe");
	assert.ok(!JSON.stringify(files["homebrew/A.json"]).includes("_features"));
});

test("copying and removing a subclass takes its features along", async () => {
	const {library, files, a} = await pMakeLibrary({A: makeClassBook()});
	await library.pDuplicate(a, "subclass", 0);
	assert.deepEqual(files["homebrew/A.json"].subclass.map(it => [it.name, it.shortName, it.subclassFeatures]), [
		["Path of Ink", "Ink", ["Ink|Sage|A|Ink|A|3"]],
		["Path of Ink (copy)", "Ink (copy)", ["Ink|Sage|A|Ink (copy)|A|3"]],
	]);
	assert.equal(files["homebrew/A.json"].subclassFeature.length, 2);
	await library.pRemove(a, "subclass", 0);
	assert.deepEqual(files["homebrew/A.json"].subclassFeature.map(it => it.subclassShortName), ["Ink (copy)"]);
	assert.deepEqual(library.findUsers(cls, {name: "Sage", source: "A"}).map(it => it.ent.name), ["Blot", "Path of Ink (copy)"]);
	const same = {...a.getEntry(subclass, 0), name: "Ink"};
	await library.pAdd(a, "subclass", {...same, name: "Path of Ash", shortName: "Ash"});
	await assert.rejects(library.pSaveEntry(a, "subclass", 1, {...same, name: "Path of Ash"}, pNever), /short name "Ink \(copy\)"/);
});

test("subraces of different races can have the same name", async () => {
	const race = raceName => ({name: "High", source: "A", raceName, raceSource: "PHB"});
	const {library, a} = await pMakeLibrary({A: {subrace: [race("Elf"), race("Dwarf")]}});
	assert.equal(a.find("subrace", race("Dwarf")), 1);
	await assert.rejects(library.pSaveEntry(a, "subrace", 1, race("Elf"), pNever), /already has a subrace with the name "High"/);
	assert.ok(await library.pSaveEntry(a, "subrace", 1, race("Gnome"), pNever));
});

test("items follow the abbreviation of a property", async () => {
	const {library, files, a} = await pMakeLibrary({A: {itemProperty: [{name: "Silvered", abbreviation: "SV", source: "A"}], item: [{name: "Knife", source: "A", property: ["F", "SV|A"]}]}});
	const {moved} = await library.pSaveEntry(a, "itemProperty", 0, {...a.getEntry(itemProperty, 0), abbreviation: "SIL"}, pNever);
	assert.equal(moved, 1);
	assert.deepEqual(files["homebrew/A.json"].item[0].property, ["F", "SIL|A"]);
});
