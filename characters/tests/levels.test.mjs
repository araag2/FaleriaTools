import assert from "node:assert/strict";
import {test} from "node:test";
import {changeClass, compareSheets, levelDown, levelUp, setClassLevel} from "../model/levels.js";
import {classesOf} from "../model/character.js";
import {make, sheetOf} from "./help.mjs";

/* Taking levels, and what a level brings. */

const titleOf = character => sheetOf(character).title;
/** The sheets before and after a change, compared. */
function compare (character, fn) {
	const before = sheetOf(character);
	fn(character);
	const {numbers, ...rest} = compareSheets(before, sheetOf(character));
	return {...rest, numbers: Object.fromEntries(numbers.map(({name, from, to}) => [name, [from, to]]))};
}

test("levels of classes go up and down", () => {
	const character = make({levels: {"Fighter|PHB": 5, "Wizard|PHB": 3}});
	setClassLevel(character, "Fighter|PHB", 7);
	assert.equal(titleOf(character), "Fighter 7 / Wizard 3");
	setClassLevel(character, "Fighter|PHB", 2);
	assert.equal(titleOf(character), "Fighter 2 / Wizard 3");
	setClassLevel(character, "Wizard|PHB", 30);
	assert.equal(character.levels.length, 20, "not above 20");
	setClassLevel(character, "Fighter|PHB", 0);
	assert.equal(titleOf(character), "Wizard 18");
	changeClass(character, "Wizard|PHB", "Cleric|PHB");
	assert.deepEqual(classesOf(character), [{ref: "Cleric|PHB", level: 18}]);
	levelDown(character);
	assert.equal(titleOf(character), "Cleric 17");
});

test("a level shows what is new: numbers, features and choices", () => {
	const fighter = make({levels: {"Fighter|PHB": 4}, scores: [16, 10, 14, 10, 10, 10]});
	const {numbers, features} = compare(fighter, it => levelUp(it, "Fighter|PHB"));
	assert.deepEqual(numbers["Hit points"], [36, 44]);
	assert.deepEqual([numbers.Proficiency, numbers["Attacks with one action"]], [["+2", "+3"], [null, 2]]);
	assert.deepEqual(features.map(it => it.name), ["Extra Attack"]);

	const wizard = make({levels: {"Wizard|PHB": 2}, picks: {"class/Wizard|PHB/subclass": ["Evocation|PHB"]}, scores: [8, 14, 14, 16, 10, 10]});
	const news = compare(wizard, it => levelUp(it, "Wizard|PHB"));
	assert.deepEqual([news.numbers["1st level slots"], news.numbers["2nd level slots"]], [[3, 4], [null, 2]]);
	assert.ok(news.choices.some(it => it.label === "Spellbook" && it.count === 10) && news.choices.some(it => it.label === "Prepared spells"));
});

test("a second class brings less than the first one", () => {
	const character = make({levels: {"Wizard|PHB": 1}, scores: [16, 14, 14, 16, 10, 10]});
	const {numbers} = compare(character, it => levelUp(it, "Fighter|PHB"));
	const {grants, saves, choices, hp} = sheetOf(character);
	assert.ok(grants.some(it => it.kind === "armor" && it.name === "medium") && !grants.some(it => it.kind === "armor" && it.name === "heavy"), "no heavy armor");
	assert.ok(!saves.str.isProficient && saves.int.isProficient, "the saving throws of the first class");
	assert.ok(!choices.some(it => it.id === "class/Fighter|PHB/skills"), "no more skills");
	assert.equal(hp.value, (6 + 2) + (6 + 2));
	assert.ok(numbers["Second Wind"]);
});

test("from level 0 to level 1", () => {
	const character = make({aspiration: "Young Adventurer|TEST"});
	const {numbers, choices} = compare(character, it => levelUp(it, "Fighter|PHB"));
	assert.equal(titleOf(character), "Fighter 1");
	assert.deepEqual([numbers["Hit points"], numbers.Proficiency], [[7, 10], ["+1", "+2"]]);
	assert.ok(choices.some(it => it.id === "aspiration/feat"), "the feat that the Aspiration leaves");
	assert.ok(!choices.some(it => it.step === "equipment"), "it keeps the equipment it has");
});
