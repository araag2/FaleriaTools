import assert from "node:assert/strict";
import fs from "node:fs";
import {test} from "node:test";
import {Copies} from "../editor/copies.js";
import {FormError, clone, isSame} from "../editor/fields.js";
import {readJson, site} from "./site.mjs";

const own = {
	"grey ogre": {name: "Grey Ogre", source: "Test", _copy: {name: "Ogre", source: "MM"}, str: 21},
	"loop a": {name: "Loop A", source: "Test", _copy: {name: "Loop B", source: "Test"}},
	"loop b": {name: "Loop B", source: "Test", _copy: {name: "Loop A", source: "Test"}},
};
const byKey = list => new Map(list.map(it => [`${it.name}|${it.source}`.toLowerCase(), it]));
const official = {
	monster: byKey(fs.globSync("data/bestiary/bestiary-*.json").flatMap(file => readJson(file).monster)),
	item: byKey(readJson("data/items.json").item),
};
const copies = new Copies(site, async (prop, name, source) => {
	if (source.toLowerCase() === "test") return own[name.toLowerCase()];
	return official[prop].get(`${name}|${source}`.toLowerCase());
});

/** What is stored after `change` edits the full stat block of `stored`. Checks that it gives exactly that stat block. */
async function pStore (stored, change) {
	const full = await copies.pResolve("monster", stored);
	change(full);
	const out = await copies.pMakeCopy("monster", full, stored);
	assert.ok(isSame(await copies.pResolve("monster", out), Object.fromEntries(Object.entries(full).filter(([, v]) => v != null))));
	return out;
}

const horse = {name: "Riding Warhorse", source: "Test", _copy: {name: "Warhorse", source: "MM"}};

test("a copy shows its base's stats and stores only what differs", async () => {
	const full = await copies.pResolve("monster", horse);
	assert.equal(full.name, "Riding Warhorse");
	assert.equal(full.str, 18);
	assert.equal(await copies.pMakeCopy("monster", full, horse), horse);

	assert.deepEqual(await pStore(horse, it => { it.str = 20; it.trait = []; delete it.cr; }), {...horse, cr: null, str: 20, _copy: {...horse._copy, _mod: {trait: {mode: "removeArr", names: "Trampling Charge"}}}});
});

test("traits and actions are stored one change at a time", async () => {
	const kick = {name: "Kick", entries: ["Kicks."]};
	const added = await pStore(horse, it => it.action.push(clone(kick)));
	assert.deepEqual(added._copy._mod, {action: {mode: "appendArr", items: kick}});

	const changed = await pStore(added, it => { it.action.unshift({name: "First", entries: ["x"]}); it.action[1].entries = ["New."]; });
	assert.deepEqual(changed._copy._mod.action.map(it => it.mode), ["appendArr", "replaceArr", "insertArr"]);

	const reordered = await pStore(added, it => it.action.reverse());
	assert.deepEqual(reordered._copy._mod, {action: {mode: "insertArr", index: 0, items: kick}});

	// Changes go by name, so a list with the same name twice is stored whole
	const doubled = await pStore(added, it => it.action.push(clone(kick)));
	assert.deepEqual([doubled.action.length, doubled._copy._mod], [3, undefined]);
});

test("copies of copies, and what can't be a base", async () => {
	const full = await copies.pResolve("monster", {name: "Old Ogre", source: "Test", _copy: {name: "Grey Ogre", source: "Test"}, int: 9});
	assert.deepEqual([full.str, full.int, full.con], [21, 9, 16]);
	await assert.rejects(copies.pResolve("monster", {name: "X", source: "Test", _copy: {name: "Nobody", source: "MM"}}), FormError);
	await assert.rejects(copies.pResolve("monster", own["loop a"]), /in a circle/);
});

test("every official copy can be shown, and is stored the same while nothing changes", async () => {
	const all = [...official.monster.values()].filter(it => it._copy);
	assert.ok(all.length > 1000);
	for (const ent of all) {
		const full = await copies.pResolve("monster", ent);
		assert.ok(full.hp && !full._copy, ent.name);
		assert.equal(await copies.pMakeCopy("monster", full, ent), ent);
		await pStore(ent, it => { it.languages = ["Test"]; it.action = [...(it.action ?? []), {name: "Test", entries: ["x"]}]; });
	}
});

test("other types can be copies too", async () => {
	const ent = [...official.item.values()].find(it => it._copy);
	const full = await copies.pResolve("item", ent);
	assert.ok(full.rarity && !full._copy);
	const stored = await copies.pMakeCopy("item", {...full, rarity: "rare", tier: "minor"}, ent);
	assert.deepEqual([stored.rarity, stored._copy.name], ["rare", ent._copy.name]);
});
