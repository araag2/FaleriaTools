import assert from "node:assert/strict";
import {test} from "node:test";
import {Book} from "../editor/books.js";
import {getOutdated, getVersions, makeVersion} from "../editor/types/item-versions.js";
import {readJson} from "./site.mjs";

const makeBook = (...items) => new Book("homebrew/A.json", {data: {_meta: {sources: [{json: "A"}]}, item: items.map(it => ({source: "A", ...it}))}});
const flail = {name: "Flail", source: "A", type: "M", rarity: "none", value: 1000, weaponCategory: "martial", dmg1: "1d8"};

test("a version has the bonus, a higher rarity and a sentence that says so", () => {
	assert.deepEqual(makeVersion(flail, 2), {
		name: "+2 Flail",
		source: "A",
		type: "M",
		rarity: "rare",
		weaponCategory: "martial",
		dmg1: "1d8",
		bonusWeapon: "+2",
		entries: ["You have a +2 bonus to attack and damage rolls made with this magic weapon."],
	});
	assert.equal(makeVersion({name: "Shield", type: "S", rarity: "common"}, 1).bonusAc, "+1");
	const wand = makeVersion({name: "Wand of Webs", type: "WD|DMG", rarity: "rare", entries: ["Shoots webs."]}, 3);
	assert.deepEqual([wand.bonusSpellAttack, wand.bonusSpellSaveDc, wand.rarity, wand.entries.length], ["+3", "+3", "legendary", 2]);
});

test("a bonus that is already there is raised, not added again", () => {
	const sword = {name: "Sword +1", type: "M", rarity: "uncommon", bonusWeapon: "+1", entries: ["You have a +1 bonus to attack and damage rolls. Its +1 friend is happy."]};
	assert.deepEqual(makeVersion(sword, 2), {...sword, name: "Sword +2", rarity: "rare", bonusWeapon: "+2", entries: ["You have a +2 bonus to attack and damage rolls. Its +1 friend is happy."]});
});

test("official +1 items turn into their official +2 ones", () => {
	const {item} = readJson("data/items.json");
	for (const [name, source] of [["Rod of the Pact Keeper", "XDMG"], ["Moon Sickle", "TCE"], ["Wand of the War Mage", "DMG"], ["Wraps of Unarmed Power", "XDMG"]]) {
		const [plus1, plus2] = [1, 2].map(num => item.find(it => it.name === `+${num} ${name}` && it.source === source));
		const made = makeVersion(plus1, 2);
		for (const k of ["name", "rarity", "entries", ...Object.keys(plus2).filter(it => it.startsWith("bonus"))]) assert.deepEqual(made[k], plus2[k], `${name}: ${k}`);
	}
});

test("the versions that an item has, and those that need to follow a change", () => {
	const plus1 = {...makeVersion(flail, 1)};
	const book = makeBook(flail, plus1, {name: "Flail +3", type: "M"});
	assert.deepEqual(getVersions(book, flail), [{num: 1, name: "+1 Flail", index: 1}, {num: 2, name: "+2 Flail", index: -1}, {num: 3, name: "+3 Flail", index: 2}]);
	assert.deepEqual(getVersions(book, plus1).map(it => it.num), [2, 3]);
	const after = {...flail, dmg1: "2d4"};
	const outdated = getOutdated(book, flail, after);
	assert.deepEqual(outdated.map(it => [it.index, it.ent.name, it.ent.dmg1]), [[1, "+1 Flail", "2d4"], [2, "+3 Flail", "2d4"]]);
	assert.deepEqual(getOutdated(book, flail, {...flail, value: 5}), []); // versions don't have its price
	assert.deepEqual(getOutdated(book, plus1, {...plus1, dmg1: "2d4"}), []); // only the plain one leads
});
