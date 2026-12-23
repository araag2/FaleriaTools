import {addTag, changeTag, cleanPath, findEncounters, groupFighters, isInFolder, listFolders, listTags, parentOf, pathAfter, takeTag} from "../model/encounter/library.js";
import {newEncounter, readEncounter} from "../model/encounter/encounter.js";
import {see, start} from "./fight.mjs";
import assert from "node:assert/strict";
import {test} from "node:test";

/** Folders, tags and finding encounters. */

const one = (name, folder = "", tags = [], more = {}) => ({encounter: {...newEncounter(), name, folder, tags: tags.map(it => ({name: it, color: "red"}))}, title: "", changed: 0, ...more});
const names = records => records.map(it => it.encounter.name).join(", ");

test("a path is always written the same way", () => {
	assert.equal(cleanPath(" Act 1 / The mine//"), "Act 1/The mine");
	assert.equal(cleanPath(undefined), "");
	assert.equal(parentOf("Act 1/The mine"), "Act 1");
	assert.equal(parentOf("Act 1"), "");
});

test("folders are a tree, with the empty ones and those around others", () => {
	const encounters = [one("a", "Act 2/The mine"), one("b", "Act 10"), one("c", "Act 2")].map(it => it.encounter);
	assert.deepEqual(listFolders(encounters, ["Act 2/The mine/Below", "Empty"]).map(it => `${"-".repeat(it.depth)}${it.name} ${it.count}`), ["Act 2 2", "-The mine 1", "--Below 0", "Act 10 1", "Empty 0"]);
	// A name that starts like another one isn't in it
	assert.equal(isInFolder("Act 10", "Act 1"), false);
});

test("what is in a folder goes along with it", () => {
	assert.equal(pathAfter("Act 1/Mine/Below", "Act 1/Mine", "Act 2/Old mine"), "Act 2/Old mine/Below");
	assert.equal(pathAfter("Act 10", "Act 1", "Act 2"), "Act 10");
	// Without the folder, it is in the one around it
	assert.equal(pathAfter("Act 1/Mine/Below", "Act 1/Mine", parentOf("Act 1/Mine")), "Act 1/Below");
	assert.equal(pathAfter("Mine", "Mine", ""), "");
});

test("a tag is the same one everywhere", () => {
	const [a, b] = [one("a", "", ["Boss"]), one("b", "", ["boss", "Sea"])].map(it => it.encounter);
	assert.deepEqual(listTags([a, b]).map(it => `${it.name} ${it.count}`), ["Boss 2", "Sea 1"]);
	addTag(a, {name: "BOSS", color: "blue"});
	assert.equal(a.tags.length, 1);
	changeTag(b, "Boss", {name: "sea", color: "blue"});
	assert.deepEqual(b.tags, [{name: "sea", color: "blue"}]);
	takeTag(b, "SEA");
	assert.deepEqual(b.tags, []);
});

test("finding encounters", () => {
	const records = [one("Mine 10", "Act 1", ["Boss"], {title: "Lich", changed: 3}), one("Mine 9", "Act 1/Deep", ["Boss", "Sea"], {title: "5 × Goblin", changed: 1}), one("", "", [], {title: "Owlbear", changed: 2})];
	assert.equal(names(findEncounters(records, {})), "Mine 10, , Mine 9");
	assert.equal(names(findEncounters(records, {sort: "name"})), "Mine 9, Mine 10, ");
	assert.equal(names(findEncounters(records, {folder: "Act 1"})), "Mine 10, Mine 9");
	assert.equal(findEncounters(records, {folder: null})[0].title, "Owlbear");
	assert.equal(names(findEncounters(records, {search: "goblin mine"})), "Mine 9");
	assert.equal(names(findEncounters(records, {tags: ["Boss", "Sea"]})), "Mine 9");
});

test("the same creatures are together", () => {
	const {encounter, stored} = start(["Goblin|MM", 3], ["Mage|MM", 1]);
	stored("Goblin 2").damage = 99;
	stored("Goblin 3").isReserve = true;
	assert.deepEqual(groupFighters(see(encounter)).map(it => `${it.count} ${it.base} ${it.down} ${it.left}/${it.hp}${it.isReserve ? " reserve" : ""}`), ["1 Mira 0 30/30", "1 Tomas 0 44/44", "2 Goblin 1 7/14", "1 Mage 0 40/40", "1 Goblin 0 7/7 reserve"]);
});

test("a file of someone else can have anything as folder and tags", () => {
	const {folder, tags} = readEncounter({type: "faleria-encounter", version: 1, fighters: [], folder: {a: 1}, tags: [null, {name: 5}, {name: "Boss", color: 3, more: 1}]});
	assert.equal(folder, "");
	assert.deepEqual(tags, [{name: "Boss", color: ""}]);
});
