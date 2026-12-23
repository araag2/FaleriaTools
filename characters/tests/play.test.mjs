import {addItem, applyDeathSave, castSpell, gainTemporary, getUsableSlots, heal, hitDiceLeft, hitPointsOf, removeItem, setCoins, setUsed, spendHitDie, takeDamage, takeRest, toggleOn, toggleWorn} from "../model/play.js";
import {copyItem, isSameSlot} from "../model/equipment.js";
import {make, pickAll, sheetOf, worn} from "./help.mjs";
import {readDice, rollDice} from "../model/dice.js";
import {activationOf} from "../model/activation.js";
import assert from "node:assert/strict";
import {books} from "./site.mjs";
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

test("at 0 hit points, damage fails a death save, and a 20 brings the character back", () => {
	const character = make({levels: {"Fighter|PHB": 1}});
	const sheet = sheetOf(character);
	const saves = () => [character.state.deathSaves.passed, character.state.deathSaves.failed];
	character.state.concentration = "Bless";
	takeDamage(character, sheet, 50);
	assert.deepEqual([hitPointsOf(character, sheet), character.state.concentration, ...saves()], [0, null, 0, 0]);
	takeDamage(character, sheet, 3);
	applyDeathSave(character, sheet, 12);
	applyDeathSave(character, sheet, 1);
	assert.deepEqual(saves(), [1, 3]);
	applyDeathSave(character, sheet, 20);
	assert.deepEqual([hitPointsOf(character, sheet), ...saves()], [1, 0, 0]);
});

test("dice, as players and as the books write them", () => {
	assert.deepEqual(readDice("2d6 + 3"), {dice: [{count: 2, faces: 6, sign: 1}], plus: 3});
	assert.deepEqual(readDice("{@dice 1d6 + 4}"), {dice: [{count: 1, faces: 6, sign: 1}], plus: 4});
	assert.deepEqual(readDice("d8 − 1"), {dice: [{count: 1, faces: 8, sign: 1}], plus: -1});
	assert.equal(rollDice("2d6 + 3", {random: () => 0}).total, 5);
	assert.equal(rollDice("2d6 + 3", {random: () => 0.999, isCritical: true}).total, 27);
	for (let i = 0; i < 200; i++) assert.ok(rollDice("1d4").total >= 1 && rollDice("1d4").total <= 4);
});

test("rests give back what they should", () => {
	const character = make({scores: [10, 10, 14, 10, 10, 10], levels: {"Fighter|PHB": 1, "Wizard|PHB": 5, "Warlock|PHB": 2}, items: [{...worn("wand of fireballs|dmg"), isWorn: false}]});
	const sheet = pickAll(character);
	const wand = sheet.resources.find(it => it.name === "Wand of Fireballs");
	const [wind, recovery] = ["Second Wind", "Arcane Recovery"].map(name => sheet.resources.find(it => it.name === name));
	const spend = () => {
		for (const it of [wand, wind, recovery]) setUsed(character, it, 1);
		setUsed(character, wand, 7);
		Object.assign(character.state, {damage: 20, temp: 3, slots: {1: 2, 3: 1}, pactSlots: 1, exhaustion: 2, hitDice: {6: 4, 10: 1}, on: ["x"]});
	};
	const state = () => [character.state.damage, character.state.slots, character.state.pactSlots, Object.keys(character.state.uses).length, character.state.uses[wand.id] ?? 0, character.state.exhaustion, character.state.on.length];

	spend();
	assert.deepEqual(takeRest(character, sheet, "short"), ["Pact slots", "Second Wind"]);
	assert.deepEqual(state(), [20, {1: 2, 3: 1}, 0, 2, 7, 2, 0]);
	spend();
	assert.deepEqual(takeRest(character, sheet, "long"), ["Hit points", "Spell slots", "Hit dice", "Pact slots", "Second Wind", "Arcane Recovery"]);
	assert.deepEqual(state(), [0, {}, 0, 1, 7, 1, 0]);
	assert.deepEqual(hitDiceLeft(character, sheet), [{faces: 10, max: 1, left: 1}, {faces: 8, max: 2, left: 2}, {faces: 6, max: 5, left: 4}], "4 of 8 hit dice, the largest first");
	assert.deepEqual(takeRest(character, sheet, "dawn", txt => { assert.match(txt, /1d6 \+ 1/); return 5; }), ["Wand of Fireballs"]);
	assert.equal(character.state.uses[wand.id], 2);
});

test("a hit die heals", () => {
	const character = make({levels: {"Fighter|PHB": 2}});
	const sheet = sheetOf(character);
	takeDamage(character, sheet, 10);
	spendHitDie(character, sheet, 10, 7);
	assert.deepEqual([hitPointsOf(character, sheet), hitDiceLeft(character, sheet)[0].left], [sheet.hp.value - 3, 1]);
});

test("casting spends a slot of the level that is picked, and starts concentration", () => {
	const character = make({levels: {"Wizard|PHB": 3, "Warlock|PHB": 1}});
	const sheet = sheetOf(character);
	const bless = books.get("spell", "bless|phb");
	const usable = level => getUsableSlots(character, sheet.spellcasting, level).map(it => [it.level, it.left, !!it.isPact]);
	assert.deepEqual(usable(1), [[1, 4, false], [2, 2, false], [1, 1, true]]);
	castSpell(character, bless, {slot: getUsableSlots(character, sheet.spellcasting, 1)[1]});
	castSpell(character, books.get("spell", "magic missile|phb"), {slot: getUsableSlots(character, sheet.spellcasting, 1).at(-1)});
	assert.deepEqual([usable(1), usable(2), character.state.concentration], [[[1, 4, false], [2, 1, false]], [[2, 1, false]], "Bless"]);
});

test("spells with uses of their own, and spells the player added", () => {
	const character = make({levels: {"Wizard|PHB": 1}, race: "Tiefling|PHB"});
	character.spells = [{ref: "Shield|PHB", to: "class/Wizard|PHB"}, {ref: "Bless|PHB", to: null}];
	const {sources} = sheetOf(character).spellcasting;
	assert.deepEqual(sources.map(it => [it.label, it.spells.map(spell => spell.ent.name)]), [["Wizard", ["Shield"]], ["Tiefling", ["Thaumaturgy"]], ["Added by you", ["Bless"]]]);
	const atThree = make({levels: {"Fighter|PHB": 3}, race: "Tiefling|PHB"});
	const rebuke = sheetOf(atThree).spellcasting.sources[0].spells.find(it => it.ent.name === "Hellish Rebuke");
	assert.equal(rebuke.use.max, 1);
	castSpell(atThree, rebuke.ent, {use: rebuke.use});
	assert.deepEqual(Object.values(atThree.state.uses), [1]);
	assert.deepEqual(takeRest(atThree, sheetOf(atThree), "long"), ["Hellish Rebuke"]);
});

test("adding, counting and removing items, and coins", () => {
	const character = make({levels: {"Fighter|PHB": 1}});
	const sheet = () => sheetOf(character);
	const potion = () => copyItem(books.get("item", "potion of healing|dmg"));
	addItem(character, sheet(), potion());
	addItem(character, sheet(), potion());
	addItem(character, sheet(), copyItem(books.get("item", "wand of fireballs|dmg")));
	addItem(character, sheet(), copyItem(books.get("item", "wand of fireballs|dmg")));
	assert.deepEqual(character.items.map(it => [it.name, it.count]), [["Potion of Healing", 2], ["Wand of Fireballs", 1], ["Wand of Fireballs", 1]]);
	removeItem(character, sheet(), character.items[0].id);
	assert.equal(character.items.length, 2);
	for (const txt of ["10", "+5", "-3", "nonsense", ""]) setCoins(character, sheet(), "gp", txt);
	assert.equal(character.coins.gp, 12);
	setCoins(character, sheet(), "gp", "-99");
	assert.equal(character.coins.gp, 0);
});

test("resistances from items that are worn, from Rage while it is on, and from the player", () => {
	const character = make({levels: {"Barbarian|PHB": 1}, items: [worn("ring of fire resistance|dmg")], grants: [{kind: "resist", name: "cold"}]});
	const resist = () => sheetOf(character).grants.filter(it => it.kind === "resist").map(it => it.name).sort();
	assert.deepEqual(resist(), ["cold", "fire"]);
	toggleOn(character, "class/Barbarian|PHB/Rage");
	assert.deepEqual(resist(), ["bludgeoning", "cold", "fire", "piercing", "slashing"]);
});

test("how a feature is used is read from its text, and can be corrected", () => {
	const of = (...entries) => activationOf({entries});
	assert.equal(of("As a bonus action, you can..."), "bonus");
	assert.equal(of("You can take a bonus action on each of your turns"), "bonus");
	assert.equal(of("When you take damage, you can use your reaction to halve it."), "reaction");
	assert.equal(of("As an action, or as a bonus action from level 5 on..."), "action");
	assert.equal(of("When you take the {@action Attack} action on your turn, you can attack twice."), "passive");
	assert.equal(of("You gain proficiency with heavy armor."), "passive");
	assert.equal(activationOf({entries: [], uses: {max: 1}}), "other");
	const character = make({levels: {"Fighter|PHB": 1}});
	const secondWind = () => sheetOf(character).features.find(it => it.name === "Second Wind");
	assert.equal(secondWind().activation, "bonus");
	character.changes[secondWind().id] = {activation: "other"};
	assert.equal(secondWind().activation, "other");
});
