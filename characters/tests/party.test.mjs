import {applyRoll, newTarget, rollFor} from "../model/encounter/outcome.js";
import {addParty, carryOver, isHurt, memberOf, newMember, newParty, restHeroes, rested, setMember} from "../model/encounter/party.js";
import {endCombat, isTouched, keepInReserve, nextTurn, resetFight, startCombat} from "../model/encounter/turns.js";
import {getCreature, see, start, party as usual} from "./fight.mjs";
import {make, sheetOf, worn} from "./help.mjs";
import {newEncounter, setMinion} from "../model/encounter/encounter.js";
import assert from "node:assert/strict";
import {buildEncounter} from "../model/encounter/build.js";
import {difficultyOf} from "../model/encounter/difficulty.js";
import {readCreature} from "../model/creatures.js";
import {setDeath} from "../model/encounter/death.js";
import {setInLair} from "../model/encounter/lair.js";
import {site} from "./site.mjs";
import {test} from "node:test";
import * as official from "../../js/encounterbuilder/consts/encounterbuilder-consts-classic.js";

/* The party between fights, characters from their files, and how hard a fight is */

const hit = (encounter, table, name, amount, kind = "damage") => applyRoll(encounter, table, rollFor({name: "Damage", damage: [{dice: `${amount}`, type: null}], kind}), [newTarget(table.fighters.find(it => it.name === name).id)]);

/* ----- Hit points between fights ----- */

test("the party is as hurt in the next fight as after the last one", () => {
	const seen = (encounter, party) => buildEncounter(encounter, {getCreature, party});
	const [first, second] = [newEncounter(), newEncounter()];
	for (const it of [first, second]) addParty(it, usual);
	const mira = (it, party) => seen(it, party).fighters.find(({name}) => name === "Mira");

	hit(first, seen(first, usual), "Mira", 12);
	startCombat(first, seen(first, usual));
	hit(first, seen(first, usual), "Mira", 5);
	assert.equal(isTouched(second), false);
	const party = carryOver(usual, seen(first, usual));
	assert.equal(isHurt(party), true);
	assert.equal(mira(first, party).left, 13);
	assert.equal(mira(second, party).left, 13);

	startCombat(second, seen(second, party));
	assert.equal(mira(second, rested(party)).left, 13, "a fight that goes on has its own hit points");
	hit(second, seen(second, party), "Mira", 3, "heal");
	endCombat(second, seen(second, party));
	assert.equal(carryOver(party, seen(second, party)).members[0].damage, 14);
	resetFight(second);
	assert.equal(mira(second, party).left, 13, "as the fight began");
	assert.equal(mira(second, rested(party)).left, 30);
});

test("one that was hurt before the first turn keeps that", () => {
	const encounter = newEncounter();
	const party = {...usual, members: [{...usual.members[0], damage: 10}]};
	addParty(encounter, party);
	const see = () => buildEncounter(encounter, {getCreature, party});
	hit(encounter, see(), "Mira", 5);
	assert.equal(see().fighters[0].left, 15);
	startCombat(encounter, see());
	nextTurn(encounter, see());
	assert.equal(see().fighters[0].left, 15);
});

test("a long rest leaves nothing behind: no wounds, temporary hit points or death saves, also for one in reserve", () => {
	const {encounter, of, stored} = start(["Goblin|MM"]);
	const [mira, tomas, goblin] = ["Mira", "Tomas", "Goblin"].map(stored);
	Object.assign(mira, {damage: 30, temp: 4});
	setDeath(encounter, see(encounter), mira.id, "failed", 2);
	keepInReserve(encounter, see(encounter), tomas.id);
	tomas.damage = 7;
	goblin.damage = 3;
	restHeroes(encounter);
	assert.deepEqual([mira, tomas, goblin].map(({damage, temp}) => [damage, temp]), [[0, 0], [0, 0], [3, 0]]);
	mira.damage = 30;
	assert.equal(of("Mira").death.failed, 0, "down again, the saves start over");
});

/* ----- From the file of a character ----- */

test("a character file gives its numbers, and brings the same character up to date", () => {
	const character = make({name: "Brakka", scores: [16, 14, 16, 8, 10, 10], levels: {"Barbarian|PHB": 5}, items: [worn("greataxe|phb"), worn("ring of fire resistance|dmg")]});
	const member = memberOf(character, sheetOf(character));
	const {name, level, ac, hp, initiative, passive, more} = member;
	assert.deepEqual({name, level, ac, hp, initiative, passive, speed: more.speed}, {name: "Brakka", level: 5, ac: 15, hp: 55, initiative: 2, passive: 10, speed: "40 ft."});
	assert.deepEqual([more.abilities.str, more.saves.str, more.saves.int], [16, 6, -1]);

	const party = {...newParty(), members: [{...newMember(), name: "brakka ", player: "Rui", hp: 40}]};
	setMember(party, member);
	setMember(party, {...member, level: 6});
	assert.deepEqual(party.members.map(it => [it.name, it.player, it.level, it.hp]), [["Brakka", "Rui", 6, 55]]);
	setMember(party, {...member, character: "another", name: "Brakka"});
	assert.equal(party.members.length, 2, "another character with the same name");
	const encounter = newEncounter();
	addParty(encounter, party);
	const [fighter] = buildEncounter(encounter, {getCreature, party}).fighters;
	assert.deepEqual([fighter.saves.str, fighter.speed], [6, "40 ft."]);
});

test("what a character resists counts", () => {
	const party = {...newParty(), members: [{...newMember(), name: "Brakka", hp: 40, more: {defenses: {resist: [{types: ["fire"], note: ""}], immune: [], vulnerable: [], conditionImmune: []}}}]};
	const encounter = newEncounter();
	addParty(encounter, party);
	const table = buildEncounter(encounter, {getCreature, party});
	const [{amount}] = applyRoll(encounter, table, rollFor({name: "Fire", damage: [{dice: "11", type: "fire"}], kind: "damage"}), [newTarget(table.fighters[0].id)]);
	assert.equal(amount, 5);
});

/* ----- How hard it is ----- */

test("difficulty: experience points against what the party can take", () => {
	const {encounter, of} = start(["Goblin|MM", 4], ["Ogre|MM"]);
	const members = Array.from({length: 4}, (_, i) => ({...newMember(), id: `${i}`, level: 3}));
	const look = (count = 4) => {
		const party = {...newParty(), members: members.slice(0, count)};
		const {fighters} = buildEncounter(encounter, {getCreature, party});
		return difficultyOf([...fighters.filter(it => !it.hero), ...party.members.map(it => ({hero: it.id, side: "party", level: it.level}))]);
	};
	const {id, xp, times, budget} = look();
	assert.deepEqual({id, xp, times, budget}, {id: "hard", xp: 650, times: 2, budget: {easy: 300, medium: 600, hard: 900, deadly: 1600}});
	assert.deepEqual([look(2).times, look(2).id], [2.5, "deadly"], "a small party has it harder");
	setMinion(encounter, [1, 2, 3, 4].map(it => of(`Goblin ${it}`).id), true);
	const alone = look();
	assert.deepEqual([alone.id, alone.xp, alone.times, alone.left.length], ["easy", 450, 1, 4]);
	assert.equal(difficultyOf(see(start().encounter).fighters), null);
});

test("in its lair, a creature is worth more", () => {
	const {encounter, of} = start(["Adult Black Dragon|XMM"]);
	const {id, xp} = of("Adult Black Dragon");
	setInLair(encounter, id, true);
	assert.deepEqual([xp, of("Adult Black Dragon").xp], [11500, 13000]);
});

test("the tables are those of the site", () => {
	const party = level => Array.from({length: 4}, () => ({hero: "x", side: "party", level}));
	for (let level = 1; level <= 20; level++) {
		const {budget} = difficultyOf([...party(level), {side: "foe", xp: 10}]);
		for (const tier of official.TIERS) assert.equal(budget[tier], 4 * official.TIER_TO_LEVEL_XP[tier][level], `${tier} at level ${level}`);
	}
	official.MONSTER_COUNT_TO_XP_MULTIPLIER.forEach((times, i) => assert.equal(difficultyOf([...party(5), ...Array.from({length: i + 1}, () => ({side: "foe", xp: 10}))]).times, times));
	for (const [cr, xp] of Object.entries(site.Parser.XP_CHART_ALT)) assert.equal(readCreature({name: "x", source: "x", cr}).xp, xp, `CR ${cr}`);
});
