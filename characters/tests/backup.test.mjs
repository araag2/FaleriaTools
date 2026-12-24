import assert from "node:assert/strict";
import {test} from "node:test";
import {filesIn, makeBackup, needsCopy} from "../model/backup.js";
import {newCharacter, readCharacter} from "../model/character.js";
import {MAX_ROLLS, keepRoll} from "../model/roll-log.js";
import {make} from "./help.mjs";

const DAY = 24 * 60 * 60 * 1000;

test("a copy of all characters gives them back, and a file with one still works", () => {
	const all = [{...make({levels: {"Fighter|PHB": 3}}), name: "Bram"}, {...newCharacter(), name: "Ysolde"}];
	const again = JSON.parse(JSON.stringify(makeBackup("character", all)));
	assert.deepEqual(filesIn(again, "character").map(readCharacter), all);
	assert.deepEqual(filesIn(JSON.parse(JSON.stringify(all[0])), "character").map(readCharacter), [all[0]]);
	assert.deepEqual(filesIn(makeBackup("character", []), "character"), []);
	for (const wrong of [null, [1, 2], makeBackup("encounter", all), {type: "faleria-backup", kind: "character"}]) assert.throws(() => filesIn(wrong, "character").map(readCharacter), /isn't a Faleria character/);
});

test("the reminder comes when changes have no copy for more than a week", () => {
	const now = 100 * DAY;
	const ask = record => needsCopy({exported: null, ...record}, now);
	assert.equal(ask({created: now - DAY, changed: now}), false, "it is new");
	assert.equal(ask({created: now - 8 * DAY, changed: now}), true);
	assert.equal(ask({changed: now - DAY}), true, "from before the app knew when it was made");
	assert.equal(ask({created: 0, exported: now - 6 * DAY, changed: now}), false);
	assert.equal(ask({created: 0, exported: now - 8 * DAY, changed: now}), true);
	assert.equal(ask({created: 0, exported: now - 8 * DAY, changed: now - 9 * DAY}), false, "nothing changed since the copy");
});

test("the last rolls: another way to roll takes the place of the roll", () => {
	let rolls = [];
	const roll = (label, total, opts) => { rolls = keepRoll(rolls, {label, total, at: total}, opts); };
	roll("Stealth", 7);
	roll("Stealth, advantage", 18, {isAgain: true});
	assert.deepEqual(rolls, [{label: "Stealth, advantage", total: 18, at: 7}], "when it was rolled stays");
	roll("Longsword", 21);
	assert.deepEqual(rolls.map(it => it.label), ["Longsword", "Stealth, advantage"]);
	for (let i = 0; i < 60; i++) roll(`Roll ${i}`, i);
	assert.deepEqual([rolls.length, rolls[0].label], [MAX_ROLLS, "Roll 59"]);
});
