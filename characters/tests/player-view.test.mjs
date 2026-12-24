import assert from "node:assert/strict";
import {addEffect} from "../model/encounter/effects.js";
import {find, setMinion} from "../model/encounter/encounter.js";
import {namesFor, readView, usualRules, viewFor} from "../model/encounter/player-view.js";
import {see, start} from "./fight.mjs";
import {moveToLair, nextTurn, setInitiative, startCombat} from "../model/encounter/turns.js";
import {test} from "node:test";

/** What players see of a fight, and above all what they don't. */

const RULES = usualRules();
const OPEN = {hp: "numbers", names: true, ac: true, effects: true, tags: true};
/** Every way in which the DM can set it. */
const ALL_RULES = ["numbers", "bar", "words", "none"].flatMap(hp => [true, false].flatMap(names => [true, false].map(more => ({hp, names, ac: more, effects: more, tags: more}))));

/** A fight that has started: each with its initiative by name. */
function begin (kinds, initiative) {
	const it = start(...kinds);
	setInitiative(it.encounter, see(it.encounter), Object.fromEntries(Object.entries(initiative).map(([name, value]) => [it.of(name).id, value])));
	startCombat(it.encounter, see(it.encounter));
	return it;
}
const view = (encounter, rules = OPEN) => viewFor(encounter, see(encounter), rules);
const look = (encounter, rules) => view(encounter, rules).fighters.map(it => it.name);
const next = encounter => nextTurn(encounter, see(encounter));

test("players see nothing until the fight starts", () => {
	const {encounter} = start(["Goblin|MM", 2]);
	assert.equal(view(encounter), null);
});

test("they see hit points as the DM wants", () => {
	const {encounter, of, stored} = begin([["Ogre|MM"]], {Mira: 20, Tomas: 10, Ogre: 5});
	const ogre = rules => view(encounter, {...OPEN, ...rules}).fighters.find(it => it.name === "Ogre");
	assert.deepEqual([of("Ogre").hp, ogre({hp: "numbers"}).hp, ogre({hp: "numbers"}).ac], [59, {left: 59, max: 59, temp: 0}, 11]);
	stored("Ogre").damage = 20;
	assert.deepEqual([ogre({hp: "bar"}).hp, ogre({hp: "words"}).hp, ogre({hp: "words"}).state], [{share: 0.7}, null, "Hurt"]);
	stored("Ogre").damage = 30;
	assert.equal(ogre({hp: "words"}).state, "Bloodied");
	stored("Ogre").damage = 58;
	assert.deepEqual([ogre({hp: "words"}).state, ogre({hp: "bar"}).hp, ogre({hp: "none"}).state], ["Almost down", {share: 0.05}, ""]);
	stored("Ogre").damage = 59;
	assert.deepEqual([ogre({hp: "none"}).state, ogre({hp: "none"}).hp, ogre({ac: false}).ac], ["Down", null, null]);
	// Characters are no secret
	stored("Mira").damage = 12;
	assert.deepEqual(view(encounter, {...OPEN, hp: "none", ac: false}).fighters[0].hp, {left: 18, max: 30, temp: 0});
	stored("Mira").damage = 30;
	assert.equal(view(encounter).fighters[0].state, "Dying");
});

test("names: the usual, none, or another one", () => {
	const {encounter, stored} = begin([["Goblin|MM", 2], ["Ogre|MM"]], {"Mira": 20, "Tomas": 10, "Goblin 1": 15, "Goblin 2": 15, "Ogre": 5});
	assert.deepEqual(look(encounter), ["Mira", "Goblin 1", "Goblin 2", "Tomas", "Ogre"]);
	assert.deepEqual(look(encounter, {...OPEN, names: false}), ["Mira", "Enemy 1", "Enemy 2", "Tomas", "Enemy 3"]);
	stored("Ogre").alias = "Hooded figure";
	const shown = view(encounter).fighters.at(-1);
	assert.deepEqual([shown.name, shown.picture, shown.type], ["Hooded figure", null, null]);
	assert.ok(!JSON.stringify(view(encounter)).includes("Ogre"));
	stored("Goblin 2").alias = "Hooded figure";
	assert.deepEqual(look(encounter), ["Mira", "Goblin", "Hooded figure 2", "Tomas", "Hooded figure 1"]);
});

/** What players see turn by turn, for some rounds, without what looks the same twice in a row. */
function watch (encounter, rules, rounds = 3) {
	const seen = [];
	while (encounter.combat.round <= rounds) {
		const now = JSON.stringify(view(encounter, rules));
		if (now !== seen.at(-1)) seen.push(now);
		next(encounter);
	}
	return seen;
}
test("nothing tells that someone is hidden or in reserve", () => {
	for (const hidden of [["Goblin 1"], ["Ogre"], ["Goblin 1", "Goblin 2", "Ogre"], ["Goblin 2", "Orc"]]) {
		const {encounter, stored} = begin([["Goblin|MM", 3], ["Ogre|MM"], ["Orc|MM"]], {"Mira": 12, "Tomas": 10, "Goblin 1": 15, "Goblin 2": 11, "Goblin 3": 9, "Ogre": 25, "Orc": 2});
		const ids = hidden.map(name => stored(name).id);
		for (const id of ids) find(encounter, id).isHidden = true;
		const open = structuredClone(encounter);
		open.fighters = open.fighters.filter(({id}) => !ids.includes(id));
		open.combat.turn = see(open).turns[0].id;
		for (const rules of ALL_RULES) {
			const [secret, plain] = [encounter, open].map(it => watch(structuredClone(it), rules));
			assert.ok(plain.length > 5);
			// Until one of those they see has a turn, it is nobody's
			if (secret.length > plain.length) assert.equal(JSON.parse(secret.shift()).turn, null);
			assert.deepEqual(secret, plain);
		}
		const waiting = structuredClone(encounter);
		for (const id of ids) Object.assign(find(waiting, id), {isHidden: false, isReserve: true});
		waiting.combat.turn = open.combat.turn;
		assert.deepEqual(watch(waiting, OPEN), watch(structuredClone(open), OPEN));
	}
});

test("what is only for the DM isn't sent", () => {
	const {encounter, stored, of} = begin([["Adult Red Dragon|MM"], ["Mage|MM", 2]], {"Mira": 20, "Tomas": 10, "Adult Red Dragon": 15, "Mage 1": 12, "Mage 2": 8});
	const table = () => see(encounter);
	encounter.name = "SECRET title";
	encounter.tags = [{name: "SECRET label", color: "red"}];
	Object.assign(stored("Mage 1"), {isHidden: true, alias: "SECRET alias"});
	stored("Adult Red Dragon").phases = [{id: "a", name: "SECRET phase", at: 100, hp: null, note: "SECRET plan"}];
	moveToLair(encounter, table(), of("Adult Red Dragon").id, true);
	setMinion(encounter, [stored("Mage 2").id], true);
	const [mira, dragon, hidden] = ["Mira", "Adult Red Dragon", "Mage 1"].map(name => stored(name).id);
	addEffect(encounter, table(), {kind: "tag", name: "SECRET tag", color: "red", on: [mira, dragon]});
	addEffect(encounter, table(), {kind: "effect", name: "Hold Person", note: "SECRET note", on: [mira], from: hidden, isConcentration: true, save: {ability: "wis", dc: 14}});
	addEffect(encounter, table(), {kind: "effect", name: "Detect Thoughts", on: [], from: hidden});
	addEffect(encounter, table(), {kind: "condition", name: "prone", on: [dragon, hidden]});
	for (let i = 0; i < 12; i++) {
		for (const rules of ALL_RULES) {
			const txt = JSON.stringify(view(encounter, {...rules, tags: false}));
			assert.ok(!/SECRET|Mage 1|Detect|lair|minion|phase|legendary/i.test(txt), txt);
			assert.ok(!txt.includes(hidden));
			assert.ok(txt.includes("Hold Person"));
			assert.equal(txt.includes("Prone"), rules.effects);
			assert.equal(txt.includes("Dragon"), rules.names);
			assert.equal(txt.includes("256"), rules.hp === "numbers");
		}
		next(encounter);
	}
	const [fighter] = view(encounter).fighters;
	assert.deepEqual(Object.keys(fighter), ["id", "side", "name", "picture", "type", "initiative", "ac", "hp", "state", "effects"]);
	assert.deepEqual(Object.keys(fighter.effects[0]), ["kind", "sign", "name", "color", "isHeld"]);
	assert.ok(namesFor(table(), RULES).size === 4);
});

test("a view from another device is only taken as far as it is one", () => {
	const {encounter} = begin([["Goblin|MM", 2]], {"Mira": 20, "Tomas": 10, "Goblin 1": 15, "Goblin 2": 15});
	const sent = view(encounter);
	assert.deepEqual(readView(JSON.parse(JSON.stringify(sent)), () => true), sent);
	for (const it of [null, "text", 3]) assert.equal(readView(it, () => true), null);
	assert.deepEqual(readView({fighters: "x", round: "2", turn: {}}, () => true), {round: 1, turn: null, fighters: []});
	const [odd] = readView({fighters: [{id: 4, side: "x", name: "a".repeat(500), picture: "https://example.com/a.png", hp: {share: 40}, ac: "<b>", effects: [{kind: "x", name: 3}], more: 1}]}, url => !url.includes("example.com")).fighters;
	assert.deepEqual(odd, {id: "", side: "foe", name: "a".repeat(80), picture: null, type: null, initiative: null, ac: null, hp: {share: 1}, state: "", effects: [{kind: "effect", sign: "", name: "", color: "", isHeld: false}]});
	assert.equal(readView({fighters: Array.from({length: 5000}, () => ({}))}, () => true).fighters.length, 200);
});
