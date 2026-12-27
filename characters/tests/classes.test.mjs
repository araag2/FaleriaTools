import {make, pickAll, sheetOf} from "./help.mjs";
import {test} from "node:test";
import {books} from "./site.mjs";
import assert from "node:assert/strict";
import {refOf, subclassRef} from "../model/character.js";

/*
 * Every class and subclass, from level 1 to 20, with the first option of every choice: nothing breaks, nothing is left
 * to choose, and nothing is shown as code. The numbers themselves are checked in build.test.mjs.
 */
/**
 * What may have nothing to choose from: the custom books are still being written, so a class of theirs can be without subclasses or spells,
 * and the site hides the feats and weapons that some 2024 classes ask for.
 */
const MAY_BE_EMPTY = /^class\/[^/]+\|F\w+\/subclass$|\|XPHB\/(Epic Boon|Fighting Style|mastery)$|\/Spell Sniper\|PHB\/spells\/known\//;
const RAW = /\{@|\[object|undefined|NaN|\|[A-Z]{2,}/;

function check (character, what) {
	const sheet = pickAll(character);
	assert.deepEqual(sheet.missing, [], `${what}: entries that don't exist`);
	const open = sheet.choices.filter(it => it.missing && !(MAY_BE_EMPTY.test(it.id) && !it.options().length));
	assert.deepEqual(open.map(it => `${it.id} (${it.picked.length}/${it.count})`), [], `${what}: choices without enough options`);
	assert.equal(new Set(sheet.choices.map(it => it.id)).size, sheet.choices.length, `${what}: every choice has its own id`);
	assert.equal(new Set(sheet.features.map(it => it.id)).size, sheet.features.length, `${what}: every feature has its own id`);
	for (const it of sheet.choices) {
		assert.ok(it.label && !RAW.test(it.label), `${what}: the label "${it.label}"`);
		for (const option of it.options()) assert.ok(option.label && !RAW.test(option.label), `${what}: the option "${option.label}" of ${it.id}`);
	}
	for (const it of [sheet.hp, sheet.ac, sheet.initiative, ...Object.values(sheet.skills).map(it => it.total), ...sheet.attacks.flatMap(it => [it.hit, it.damage])]) assert.ok(Number.isInteger(it.value), `${what}: ${JSON.stringify(it)}`);
	for (const it of sheet.resources) assert.ok(it.max > 0 && (Number.isInteger(it.max) || it.max === Infinity), `${what}: uses of ${it.name}`);
	return sheet;
}

for (const cls of books.list("class")) {
	const ref = refOf(cls);
	const subclasses = books.subclasses(ref);
	test(`${cls.name}: ${subclasses.length} subclasses, 20 levels`, () => {
		for (const sub of subclasses.length ? subclasses : [null]) {
			const character = make({scores: [14, 14, 14, 14, 14, 14], levels: {[ref]: 1}});
			// Choosing starts where the subclass does, and then again at the levels where there is most to choose
			if (sub) character.picks[`class/${ref}/subclass`] = [subclassRef(sub)];
			let hp = 0;
			for (let level = 1; level <= 20; level++) {
				character.levels = Array.from({length: level}, () => ({class: ref}));
				const what = `${cls.name} ${level}${sub ? ` (${sub.name})` : ""}`;
				const sheet = [1, 3, 11, 20].includes(level) ? check(character, what) : sheetOf(character);
				assert.deepEqual(sheet.missing, [], what);
				assert.ok(sheet.hp.value > hp, `${what}: more hit points with every level`);
				hp = sheet.hp.value;
			}
		}
	});
}

test("every race, background and feat", () => {
	const levels = {"Fighter|PHB": 1};
	for (const it of books.list("race")) check(make({levels, race: refOf(it)}), it.name);
	for (const it of books.list("background")) check(make({levels, background: refOf(it)}), it.name);
	for (const it of books.list("feat")) check(make({levels: {"Fighter|PHB": 4}, picks: {"class/Fighter|PHB/asi/4": [refOf(it)]}}), it.name);
});

test("building a sheet is fast", () => {
	const character = make({scores: [14, 14, 14, 14, 14, 14], levels: {"Wizard|PHB": 20}});
	pickAll(character);
	const start = performance.now();
	for (let i = 0; i < 20; i++) sheetOf(character);
	const each = (performance.now() - start) / 20;
	assert.ok(each < 50, `${each} ms`);
});
