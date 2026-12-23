import {gainTemporary, heal, hitPointsOf, setUsed, takeDamage, toggleOn, toggleWorn} from "../model/play.js";
import {make, sheetOf, worn} from "./help.mjs";
import assert from "node:assert/strict";
import {isSameSlot} from "../model/equipment.js";
import {test} from "node:test";

test("damage, temporary hit points and healing", () => {
	const character = make({scores: [10, 10, 14, 10, 10, 10], levels: {"Fighter|PHB": 1}});
	const sheet = sheetOf(character);
	const left = () => [hitPointsOf(character, sheet), character.state.temp];
	gainTemporary(character, 5);
	gainTemporary(character, 3);
	assert.deepEqual(left(), [12, 5]);
	takeDamage(character, sheet, 7);
	assert.deepEqual(left(), [10, 0]);
	character.state.deathSaves.failed = 2;
	takeDamage(character, sheet, 100);
	assert.deepEqual(left(), [0, 0]);
	heal(character, sheet, 4);
	assert.deepEqual([...left(), character.state.deathSaves.failed], [4, 0, 0]);
	heal(character, sheet, 100);
	assert.deepEqual(left(), [12, 0]);
});

test("uses and things that are on", () => {
	const character = make({levels: {"Fighter|PHB": 1}});
	const [secondWind] = sheetOf(character).resources;
	setUsed(character, secondWind, 3);
	assert.deepEqual(character.state.uses, {"class/Fighter|PHB/Second Wind": 1});
	setUsed(character, secondWind, 0);
	assert.deepEqual(character.state.uses, {});
	toggleOn(character, "a");
	toggleOn(character, "b");
	toggleOn(character, "a");
	assert.deepEqual(character.state.on, ["b"]);
});

test("one armor and one shield are worn at a time", () => {
	const character = make({levels: {"Fighter|PHB": 1}, items: [worn("chain mail|phb"), {...worn("leather armor|phb"), isWorn: false}, worn("shield|phb"), worn("dagger|phb")]});
	toggleWorn(character, sheetOf(character), character.items[1].id, isSameSlot);
	assert.deepEqual(character.items.map(it => it.isWorn), [false, true, true, true]);
	toggleWorn(character, sheetOf(character), character.items[2].id, isSameSlot);
	assert.deepEqual(character.items.map(it => it.isWorn), [false, true, false, true]);
});

test("items follow from what was picked until play changes them", () => {
	const character = make({levels: {"Fighter|PHB": 1}, picks: {"class/Fighter|PHB/equipment": ["items"], "class/Fighter|PHB/equipment/0": ["a"]}});
	character.items = null;
	const sheet = sheetOf(character);
	toggleWorn(character, sheet, sheet.items[0].id, isSameSlot);
	assert.deepEqual([character.items[0].name, character.items[0].isWorn, sheet.items[0].isWorn], ["Chain Mail", false, true]);
});
