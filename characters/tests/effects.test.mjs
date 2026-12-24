import {addEffect, answer, changeEffect, concentrationOf, effectsOf, endEffect, takeEffect} from "../model/encounter/effects.js";
import {applyRoll, newTarget, rollFor} from "../model/encounter/outcome.js";
import {bringIn, endCombat, isTouched, keepInReserve, nextTurn, removeFighter, resetFight, rollInitiative, setInitiative, startCombat} from "../model/encounter/turns.js";
import {duplicate, readEncounter} from "../model/encounter/encounter.js";
import {see, start} from "./fight.mjs";
import assert from "node:assert/strict";
import {test} from "node:test";

/** What lasts for a while, reserves, and starting over. */

/** A combat in this order: Mira, Mage, Goblin 1, Goblin 2, Tomas */
function fight () {
	const out = start(["Mage|MM"], ["Goblin|MM", 2]);
	const {encounter, of} = out;
	const id = name => of(name).id;
	setInitiative(encounter, see(encounter), {[id("Mira")]: 20, [id("Mage")]: 15, [id("Goblin 1")]: 10, [id("Goblin 2")]: 10, [id("Tomas")]: 5});
	startCombat(encounter, see(encounter));
	const add = (more, ...names) => addEffect(encounter, see(encounter), {...more, on: names.map(id)});
	/** Turns until it is theirs. Gives what was told on the way. */
	const goTo = name => {
		const news = [];
		do news.push(...nextTurn(encounter, see(encounter))); while (see(encounter).current.name !== name);
		return news;
	};
	const has = name => effectsOf(encounter, id(name)).map(it => it.name).join(", ");
	const hit = (name, amount) => applyRoll(encounter, see(encounter), rollFor({name: "Damage", damage: [{dice: `${amount}`, type: null}]}), [newTarget(id(name))]);
	return {...out, id, add, goTo, has, hit};
}

test("conditions are shared by those who have them, and end once nobody does", () => {
	const {encounter, add, has, id} = fight();
	const prone = add({kind: "condition", name: "prone"}, "Goblin 1");
	assert.equal(add({kind: "condition", name: "prone"}, "Goblin 2", "Goblin 1"), prone);
	assert.deepEqual([has("Goblin 1"), has("Goblin 2"), encounter.effects.length], ["prone", "prone", 1]);
	takeEffect(encounter, see(encounter), prone.id, id("Goblin 1"));
	assert.deepEqual([has("Goblin 1"), has("Goblin 2")], ["", "prone"]);
	takeEffect(encounter, see(encounter), prone.id, id("Goblin 2"));
	assert.equal(encounter.effects.length, 0);
	add({name: "Bless"}, "Mira");
	add({name: "Bless"}, "Mira");
	assert.equal(encounter.effects.length, 2, "spells can come from two casters");
});

test("a save that is asked still counts for one that went in reserve", () => {
	const {encounter, add, goTo, id} = fight();
	add({name: "Hold", save: {ability: "wis", dc: 12}}, "Goblin 1");
	goTo("Goblin 2");
	keepInReserve(encounter, see(encounter), id("Goblin 1"));
	assert.equal(encounter.checks.length, 1);
	assert.deepEqual(answer(encounter, see(encounter), encounter.checks[0].id, true), ["Goblin 1 is free of Hold."]);
});

test("concentration: on one thing at a time, and gone once helpless or down", () => {
	const {encounter, add, has, hit, id} = fight();
	const from = id("Mage");
	add({name: "Hold Person", from, isConcentration: true}, "Mira", "Tomas");
	assert.deepEqual([has("Mira"), has("Mage"), concentrationOf(encounter, from).name], ["Hold Person", "Hold Person", "Hold Person"]);
	add({name: "Fly", from, isConcentration: true}, "Mage");
	assert.deepEqual([has("Mira"), has("Mage")], ["", "Fly"]);
	add({kind: "condition", name: "stunned"}, "Mage");
	assert.deepEqual([has("Mage"), encounter.log.flatMap(it => it.text ?? [])], ["stunned", ["Hold Person ends", "Fly ends"]]);
	const wall = add({name: "Wall of Fire", from: id("Mira"), isConcentration: true});
	assert.equal(has("Mira"), "Wall of Fire", "also without anyone who has it");
	changeEffect(encounter, see(encounter), wall.id, {from: null});
	assert.equal(wall.isConcentration, false);
	add({name: "Bless", from: id("Tomas"), isConcentration: true}, "Mira");
	hit("Tomas", 99);
	assert.deepEqual([has("Mira").includes("Bless"), encounter.checks], [false, []]);
});

test("damage asks for a save to keep concentration", () => {
	const {encounter, add, has, hit, id} = fight();
	add({name: "Slow", from: id("Mage"), isConcentration: true}, "Mira");
	hit("Mage", 5);
	hit("Mage", 26);
	hit("Mira", 10);
	assert.deepEqual(encounter.checks.map(({of, ability, dc, isConcentration}) => ({of, ability, dc, isConcentration})), [{of: id("Mage"), ability: "con", dc: 13, isConcentration: true}]);
	assert.deepEqual(answer(encounter, see(encounter), encounter.checks[0].id, true), []);
	assert.deepEqual([has("Mira"), encounter.checks], ["Slow", []]);
	hit("Mage", 1);
	assert.deepEqual(answer(encounter, see(encounter), encounter.checks[0].id, false), ["Slow ends."]);
	assert.equal(has("Mira"), "");
});

test("effects last until the start or end of somebody's turn, or a number of rounds", () => {
	const {add, has, goTo, id} = fight();
	add({name: "Shield", until: {of: id("Mira"), at: "start", left: 1}}, "Mira");
	add({name: "Guiding Bolt", until: {of: id("Mira"), at: "end", left: 2}}, "Goblin 1"); // the end of her next turn, as it is her turn now
	add({name: "Haste", until: {of: id("Mage"), at: "start", left: 3}}, "Mage");
	assert.deepEqual(goTo("Tomas"), []);
	assert.deepEqual([has("Mira"), has("Goblin 1"), has("Mage")], ["Shield", "Guiding Bolt", "Haste"]);
	assert.deepEqual(goTo("Mira"), ["Shield ends."]);
	assert.equal(has("Goblin 1"), "Guiding Bolt");
	assert.deepEqual(goTo("Mage"), ["Guiding Bolt ends."]);
	assert.deepEqual(goTo("Mage"), ["Haste ends."]);
});

test("what waits for the turn of one that is down ends all the same", () => {
	const {add, has, goTo, hit, id} = fight();
	add({name: "Hex", until: {of: id("Goblin 1"), at: "end", left: 1}}, "Mira");
	hit("Goblin 1", 50);
	goTo("Goblin 2");
	assert.equal(has("Mira"), "");
});

test("some effects can be saved against at the end of each turn", () => {
	const {encounter, add, has, goTo, id} = fight();
	const fear = add({kind: "condition", name: "frightened", save: {ability: "wis", dc: 15}, until: {of: id("Mage"), at: "start", left: 10}}, "Mira", "Tomas");
	goTo("Mage"); // past the end of Mira's turn
	assert.deepEqual(encounter.checks.map(({of, effect, dc}) => [of, effect, dc]), [[id("Mira"), fear.id, 15]]);
	assert.deepEqual(answer(encounter, see(encounter), encounter.checks[0].id, true), ["Mira is free of Frightened."]);
	assert.deepEqual([has("Mira"), has("Tomas")], ["", "frightened"]);
	endEffect(encounter, see(encounter), fear.id);
	assert.equal(has("Tomas"), "");
});

test("who leaves the fight takes along what depends on it", () => {
	const {encounter, add, has, id} = fight();
	add({name: "Web", from: id("Mage"), isConcentration: true}, "Mira");
	add({kind: "condition", name: "poisoned", from: id("Mage"), until: {of: id("Mage"), at: "end", left: 9}}, "Tomas");
	add({kind: "tag", name: "Marked"}, "Mage");
	removeFighter(encounter, see(encounter), id("Mage"));
	assert.deepEqual([has("Mira"), has("Tomas"), encounter.effects.map(it => [it.name, it.from, it.until])], ["", "poisoned", [["poisoned", null, null]]]);
});

test("reserves have no turn until they come", () => {
	const {encounter, of, names, goTo, id} = fight();
	const [{id: extra}] = duplicate(encounter, id("Goblin 1"));
	keepInReserve(encounter, see(encounter), extra);
	keepInReserve(encounter, see(encounter), id("Mage"));
	assert.equal(names(), "Mira, Goblin 1, Goblin 2, Tomas");
	assert.deepEqual(see(encounter).reserve.map(it => it.name), ["Mage", "Goblin 3"]);
	assert.equal(see(encounter).title, "2 characters · 3 × Goblin, Mage · Round 1");
	goTo("Tomas");
	bringIn(encounter, see(encounter), [extra]);
	setInitiative(encounter, see(encounter), rollInitiative(encounter, see(encounter)));
	assert.deepEqual([of("Goblin 3").initiative, encounter.log.at(-1).text, encounter.log.at(-1).by.name], [10, "joins the fight", "Goblin 3"]);
	keepInReserve(encounter, see(encounter), id("Tomas"));
	assert.equal(see(encounter).current.name, "Mira", "on its own turn, that goes on");
});

test("start over: everyone is as before, except what the DM made of them", () => {
	const {encounter, stored, add, hit, has, id, of} = fight();
	const [{id: extra}] = duplicate(encounter, id("Goblin 1"));
	keepInReserve(encounter, see(encounter), extra);
	const fresh = structuredClone(encounter);
	resetFight(fresh);
	assert.equal(isTouched(fresh), false);
	bringIn(encounter, see(encounter), [extra]);
	add({kind: "tag", name: "Archers", color: "blue"}, "Goblin 1");
	add({kind: "condition", name: "prone"}, "Goblin 1");
	stored("Goblin 1").changes = {ac: [17]};
	stored("Mage").used = {x: 1};
	hit("Goblin 1", 5);
	assert.equal(isTouched(encounter), true);
	resetFight(encounter);
	assert.equal(isTouched(encounter), false);
	assert.deepEqual([of("Goblin 1").left, of("Goblin 1").ac, has("Goblin 1"), encounter.combat, encounter.log], [7, 17, "Archers", null, []]);
	assert.deepEqual(see(encounter).reserve.map(it => it.name), ["Goblin 3"]);
	assert.ok(encounter.fighters.every(it => it.initiative === null));
	assert.deepEqual(duplicate(encounter, id("Goblin 1")).map(it => effectsOf(encounter, it.id)[0].name), ["Archers"], "more of them have the same tag");
});

test("the end of the fight keeps hit points, and what has no end of its own", () => {
	const {encounter, add, has, hit, id, of} = fight();
	add({name: "Bless", from: id("Mira"), isConcentration: true}, "Mira");
	add({kind: "condition", name: "poisoned"}, "Mira");
	hit("Mira", 4);
	endCombat(encounter, see(encounter));
	assert.deepEqual([has("Mira"), of("Mira").left, encounter.checks], ["poisoned", 26, []]);
});

test("encounters from before there were effects still open", () => {
	const {encounter} = fight();
	const {effects: _, checks: _2, ...old} = JSON.parse(JSON.stringify(encounter));
	for (const it of old.fighters) { delete it.isReserve; delete it.hasCome; }
	assert.deepEqual([readEncounter(old).effects, readEncounter(old).checks, see(readEncounter(old)).fighters.length], [[], [], 5]);
});
