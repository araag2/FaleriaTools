import assert from "node:assert/strict";
import fs from "node:fs";
import {test} from "node:test";
import {isSame} from "../editor/fields.js";
import {CLASS_PARTS, SUBCLASS_PARTS, getSubclassLevels} from "../editor/types/features.js";
import {readJson} from "./site.mjs";

const FILES = [...fs.globSync("data/class/class-*.json"), "homebrew/FYLT.json"];

for (const [prop, parts] of [["class", CLASS_PARTS], ["subclass", SUBCLASS_PARTS]]) {
	test(`${prop}: every entry comes back unchanged after its features are taken in and out`, () => {
		let count = 0;
		for (const data of FILES.map(readJson)) {
			const ents = data[prop] ?? [];
			parts.join(ents, data[parts.prop] ?? []).forEach((joined, i) => {
				if (ents[i]._copy) return;
				const {main, features} = parts.split(joined);
				assert.ok(isSame(main, ents[i]), `${main.name} (${main.source})`);
				const own = data[parts.prop].filter(it => parts.isOwner(ents[i], it));
				assert.equal(features.length, own.length);
				for (const it of features) assert.ok(own.some(old => isSame(old, it)), `${it.name} of ${main.name} (${main.source})`);
				count++;
			});
		}
		assert.ok(count > 20);
	});
}

const cls = {
	name: "Sage",
	source: "Own",
	classFeatures: ["Books|Sage|Own|1", {classFeature: "Path|Sage|Own|3", gainSubclassFeature: true}],
};
const features = [
	{name: "Path", className: "Sage", classSource: "Own", source: "Own", level: 3, entries: ["Choose."]},
	{name: "Books", className: "Sage", classSource: "Own", source: "Own", level: 1, entries: ["Read."]},
	{name: "Books", className: "Other", classSource: "Own", source: "Own", level: 1, entries: ["Not this one."]},
];

test("a class shows its own features by level, and which give a subclass feature", () => {
	const [{_features: shown}] = CLASS_PARTS.join([cls], features, "Own");
	assert.deepEqual(shown.map(it => [it.name, it.level, !!it._gainSubclassFeature]), [["Books", 1, false], ["Path", 3, true]]);
	assert.deepEqual(getSubclassLevels(cls), [3]);
});

test("features follow the class to a new name, and new ones are listed", () => {
	const [joined] = CLASS_PARTS.join([cls], features, "Own");
	joined.name = "Scholar";
	joined._features.push({name: "Notes", level: 2, entries: ["Write."]});
	const {main, features: stored} = CLASS_PARTS.split(joined, "Own");
	assert.deepEqual(main.classFeatures, ["Books|Scholar|Own|1", "Notes|Scholar|Own|2", {classFeature: "Path|Scholar|Own|3", gainSubclassFeature: true}]);
	assert.deepEqual(stored[1], {name: "Notes", level: 2, entries: ["Write."], className: "Scholar", classSource: "Own", source: "Own"});
	assert.ok(!("_features" in main) && stored.every(it => !("_gainSubclassFeature" in it)));
});

test("a class that got another name and other features doesn't list the old ones", () => {
	const [{_features, ...joined}] = CLASS_PARTS.join([cls], features, "Own");
	const list = names => CLASS_PARTS.split({...joined, name: "Scholar", _features: names.map(name => ({name, level: 2, entries: []}))}, "Own", cls).main.classFeatures;
	assert.deepEqual(list(["Notes"]), ["Notes|Scholar|Own|2"]);
	assert.deepEqual(list([]), []);
});

test("references inside a feature's text follow too, and aren't listed twice", () => {
	const ref = level => `Strike|Fighter|PHB|Duelist|Own|${level}`;
	const sub = {name: "Duelist", shortName: "Duelist", source: "Own", className: "Fighter", classSource: "PHB", subclassFeatures: ["Duelist|Fighter|PHB|Duelist|Own|3"]};
	const owner = {className: "Fighter", classSource: "PHB", subclassShortName: "Duelist", subclassSource: "Own", source: "Own"};
	const parts = [{name: "Duelist", level: 3, entries: ["Fight.", {type: "refSubclassFeature", subclassFeature: ref(3)}], ...owner}, {name: "Strike", level: 3, entries: ["Hit."], ...owner}];
	const [joined] = SUBCLASS_PARTS.join([sub], parts, "Own");
	assert.equal(joined._features.length, 2);
	const {main, features: stored} = SUBCLASS_PARTS.split({...joined, shortName: "Dueling"}, "Own");
	assert.deepEqual(main.subclassFeatures, ["Duelist|Fighter|PHB|Dueling|Own|3"]);
	assert.equal(stored[0].entries[1].subclassFeature, "Strike|Fighter|PHB|Dueling|Own|3");
});

test("a copy of an official class lists every feature itself", () => {
	const data = readJson("data/class/class-fighter.json");
	const [champion] = SUBCLASS_PARTS.join(data.subclass.filter(it => it.name === "Champion" && it.source === "PHB" && !it._copy), data.subclassFeature);
	const own = {...champion, source: "Own", _features: SUBCLASS_PARTS.toOwn(champion._features, "Own")};
	const {main, features: stored} = SUBCLASS_PARTS.split(own, "Own");
	assert.equal(main.subclassFeatures.length, stored.length);
	assert.ok(main.subclassFeatures.every(it => typeof it === "string" && it.includes("|Champion|Own|")));
	assert.ok(stored.every(it => it.source === "Own" && it.subclassSource === "Own" && !JSON.stringify(it).includes("refSubclassFeature")));
});
