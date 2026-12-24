import assert from "node:assert/strict";
import {test} from "node:test";
import {FormError} from "../editor/fields.js";
import {describeEntries, parseImport} from "../editor/import.js";
import {getType, guessType} from "../editor/types/index.js";
import {Database} from "../editor/database.js";
import {Library} from "../editor/books.js";
import {readJson, site} from "./site.mjs";

const parse = (data, type = null) => parseImport(JSON.stringify(data), "Own", type && getType(type));

test("one entry, a list, or a book file", () => {
	assert.deepEqual(parse({name: "Frost", source: "X", level: 1, school: "V", page: 3, srd: true}), {entries: [{type: getType("spell"), ent: {name: "Frost", source: "Own", level: 1, school: "V"}}], unclear: null});
	assert.deepEqual(parse([{name: "Wolfy", cr: "1", source: "MM", hasToken: true}]).entries[0].ent, {name: "Wolfy", cr: "1", source: "Own", token: {name: "Wolfy", source: "MM"}});
	const {entries} = parse({_meta: {}, spell: [{name: "Frost"}], item: [{name: "Rope"}, {name: "Lamp"}], siteVersion: 3, other: [1, {entries: []}]});
	assert.deepEqual(entries.map(it => [it.type.prop, it.ent.name]), [["spell", "Frost"], ["item", "Rope"], ["item", "Lamp"]]);
	assert.equal(describeEntries(entries.map(it => it.type)), "1 spell and 2 items");
});

test("what can't be read says why", () => {
	assert.throws(() => parseImport("{oops", "Own"), FormError);
	for (const it of [3, "text", null, {}, {spell: []}, [{entries: []}]]) assert.throws(() => parse(it), FormError, JSON.stringify(it));
	assert.equal(parse([{name: "Lucky", entries: ["x"]}]).unclear, "Lucky");
	assert.equal(parse([{name: "Lucky", entries: ["x"]}], "feat").entries[0].type.prop, "feat");
});

test("everything in a book of someone else refers to the new book", () => {
	const {entries} = parse({
		_meta: {sources: [{json: "Theirs"}]},
		spell: [{name: "Frost", source: "Theirs", entries: ["Like {@spell Ice|theirs|this} and {@spell Fireball|PHB}, not (Theirs)."]}],
		monster: [{name: "Big Ogre", source: "Theirs", _copy: {name: "Ogre", source: "Theirs"}}],
		class: [{name: "Tamer", source: "Theirs", classFeatures: ["Tame|Tamer|Theirs|1"]}],
		classFeature: [{name: "Tame", source: "Theirs", className: "Tamer", classSource: "Theirs", level: 1, entries: ["x"]}],
	});
	const [spell, monster, cls, ...others] = entries.map(it => it.ent);
	assert.deepEqual(spell.entries, ["Like {@spell Ice|Own|this} and {@spell Fireball|PHB}, not (Theirs)."]);
	assert.equal(monster._copy.source, "Own");
	assert.deepEqual(cls._features.map(it => [it.name, it.source, it.classSource]), [["Tame", "Own", "Own"]]);
	assert.equal(others.length, 0); // the feature came with its class
});

test("the official entries are recognised", () => {
	for (const [file, prop] of [["spells/spells-phb", "spell"], ["items", "item"], ["bestiary/bestiary-mm", "monster"], ["optionalfeatures", "optionalfeature"], ["deities", "deity"], ["races", "subrace"], ["class/class-fighter", "class"], ["class/class-fighter", "subclass"], ["magicvariants", "magicvariant"]]) {
		const ents = readJson(`data/${file}.json`)[prop].filter(it => !it._copy);
		assert.deepEqual([...new Set(ents.map(it => guessType(it)?.prop))], [prop], file);
	}
});

test("adding them to a book: replacing, keeping both, or skipping", async () => {
	const files = {
		"faleria-config.json": {},
		"homebrew/index.json": {toImport: ["Own.json"]},
		"homebrew/Own.json": {_meta: {sources: [{json: "Own"}]}, spell: [{name: "Frost", source: "Own", level: 1}], subrace: [{name: "High", source: "Own", raceName: "Elf", raceSource: "PHB"}]},
	};
	const store = {pLoad: async path => ({data: files[path], version: "1"}), pSave: async () => "2"};
	const spells = {spell: [{name: "frost", level: 2}, {name: "Ice", level: 3}], subrace: [{name: "High", raceName: "Gnome", raceSource: "PHB"}]};
	const pImport = async onClash => {
		const {library} = await Library.pLoad({store});
		const {index, ...counts} = await library.pImport(library.books[0], parse(spells).entries, onClash);
		assert.equal(index, 1, "the last one is the subrace");
		return [counts, library.books[0].data.spell.map(it => `${it.name} ${it.level}`), library.books[0].data.subrace.length];
	};
	assert.deepEqual(await pImport("replace"), [{added: 2, replaced: 1, skipped: 0}, ["frost 2", "Ice 3"], 2]);
	assert.deepEqual(await pImport("skip"), [{added: 2, replaced: 0, skipped: 1}, ["Frost 1", "Ice 3"], 2]);
	assert.deepEqual(await pImport("rename"), [{added: 3, replaced: 0, skipped: 0}, ["Frost 1", "frost 2 2", "Ice 3"], 2]);

	const {library} = await Library.pLoad({store});
	const pImportOne = async (spell, onClash) => (await library.pImport(library.books[0], parse({spell: [spell]}).entries, onClash)).index;
	assert.equal(await pImportOne({name: "Ice", level: 3}, "replace"), 1);
	assert.equal(await pImportOne({name: "Frost", level: 9}, "replace"), 0, "where the one before was, not at the end");
	assert.equal(await pImportOne({name: "Frost", level: 9}, "skip"), null);
});

test("filters, and what is hidden along with an entry", async () => {
	const files = {"faleria-config.json": {}, "homebrew/index.json": {toImport: []}};
	const store = {pLoad: async path => ({data: files[path] ?? readJson(path), version: "1"})};
	const {library} = await Library.pLoad({store});
	const database = new Database(library, Promise.resolve(site), {store});
	const pGetValues = async (prop, name, source) => {
		const type = getType(prop);
		const rows = await database.pGetRows([type.prop]);
		const found = await database.pGetFilterValues(type, rows.filter(it => it.ent.name === name && it.source === source));
		return found[0].values;
	};
	const [level, school, classes] = await pGetValues("spell", "Fireball", "PHB");
	assert.deepEqual([level, school], [[3], ["V"]]);
	assert.ok(classes.includes("Wizard") && !classes.includes("Cleric"));
	assert.deepEqual(await pGetValues("item", "Bag of Holding", "DMG"), [["uncommon"], ["wondrous"], ["Not needed"]]);
	assert.deepEqual(await pGetValues("monster", "Goblin", "MM"), [["1/4"], ["humanoid"], ["S"]]);

	const pGetNames = async (prop, name, source) => (await database.pGetHideRows((await database.pGetRows([prop])).find(it => it.ent.name === name && it.source === source))).map(it => `${it.category} ${it.name}`);
	const elf = await pGetNames("race", "Elf", "PHB");
	assert.equal(elf[0], "race Elf");
	assert.ok(elf.includes("race Elf (High)"));
	assert.ok((await pGetNames("class", "Fighter", "PHB")).includes("classFeature Second Wind"));

	const books = await database.pGetOfficialBooks();
	const kindOf = id => books.find(it => it.id === id).kind;
	assert.deepEqual(["PHB", "XGE", "SCAG", "LMoP", "TftYP", "Screen"].map(kindOf), ["Core rules", "Supplements", "Settings", "Adventures", "Adventures", "Other"]);
	assert.equal(new Set(books.map(it => it.id)).size, books.length);
});
