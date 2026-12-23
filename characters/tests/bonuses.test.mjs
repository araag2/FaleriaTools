import {Total, calculate} from "../model/bonuses.js";
import assert from "node:assert/strict";
import {test} from "node:test";

const lookup = name => ({level: 5, prof: 3, dex: 2, cha: -1, "'Rage Damage'": 2, "'Rage Damage": 2})[name];

test("formulas", () => {
	for (const [formula, value] of [
		[3, 3], ["3", 3], ["prof", 3], ["10 + dex + 2", 14], ["level / 2", 2], ["2 * level", 10], ["max(1, cha)", 1], ["min(level, 3) - 1", 2],
		["(level + 1) / 2 * 3", 9], ["-1", -1], ["-dex + 5", 3], ["'Rage Damage' + 1", 3], ["10+DEX", 12], [undefined, 0],
	]) assert.equal(calculate(formula, lookup), value, formula);
	for (const wrong of ["", "dex dex", "1 +", "foo", "max(1", "2d6", "1..2", "(1"]) assert.throws(() => calculate(wrong, lookup), /isn't a formula/, wrong);
});

test("a number knows where it comes from", () => {
	const total = new Total(["Base", 10], ["Dexterity", 0]).add("Shield", 2);
	assert.equal(total.value, 12);
	assert.deepEqual(total.parts, [["Base", 10], ["Shield", 2]]);
});
