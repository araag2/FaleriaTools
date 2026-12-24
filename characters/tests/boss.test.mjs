import {applyRoll, newTarget, outcomeOf, rollFor} from "../model/encounter/outcome.js";
import {beginPhase, leavePhase, newPhase} from "../model/encounter/phases.js";
import {creatureOf, partOf, see, start} from "./fight.mjs";
import {duplicate, find, readEncounter, setMinion} from "../model/encounter/encounter.js";
import {allCosts, canPay, costOf, setUsed, spend} from "../model/encounter/uses.js";
import {canBeInLair, readLair, setInLair} from "../model/encounter/lair.js";
import {endCombat, hasTurn, keepInReserve, moveToLair, nextTurn, removeFighter, resetFight, setInitiative, startCombat, upNext} from "../model/encounter/turns.js";
import assert from "node:assert/strict";
import {books} from "./site.mjs";
import {setDeath} from "../model/encounter/death.js";
import {test} from "node:test";

/* Minions, phases of a boss, and death saves */

await books.pLoadCreatures(["MM", "XMM", "FTD", "MOT", "VRGR"]);

/** Damage, or healing, that the DM typed. */
const hit = (encounter, {id}, amount, more = {}) => applyRoll(encounter, see(encounter), rollFor({name: "Damage", damage: [{dice: `${amount}`, type: null}], kind: "damage", ...more}), [newTarget(id)])[0];

/* ----- Minions ----- */

test("a minion drops with any damage, and takes none if it saves", () => {
	const {encounter, of} = start(["Ogre|MM", 2]);
	setMinion(encounter, [of("Ogre 1").id], true);
	assert.deepEqual([of("Ogre 1").hp, of("Ogre 2").hp], [1, 59]);
	const fire = rollFor({name: "Fire", damage: [{dice: "20", type: "fire"}], save: {ability: "dex", dc: 13, isHalf: true}, kind: "damage"});
	const saved = {...newTarget(of("Ogre 1").id), verdict: "saved"};
	assert.equal(outcomeOf(fire, of("Ogre 1"), saved).amount, 0);
	assert.equal(outcomeOf(fire, of("Ogre 2"), saved).amount, 10);
	assert.equal(hit(encounter, of("Ogre 1"), 1).isDown, true);
	const [another] = duplicate(encounter, of("Ogre 1").id);
	assert.equal(see(encounter).fighters.find(it => it.id === another.id).hp, 1, "a copy is a minion too");
	setMinion(encounter, [of("Ogre 1").id], false);
	assert.equal(of("Ogre 1").left, 59);
});

/* ----- Phases ----- */

const withPhases = (...phases) => {
	const fight = start(["Ogre|MM"]);
	fight.stored("Ogre").phases = phases.map(newPhase);
	return fight;
};

test("phases begin at their hit points, also several at once", () => {
	const {encounter, of} = withPhases({name: "Rage", at: 30, note: "It attacks twice."}, {at: 40}, {name: "Last stand", at: 10});
	assert.deepEqual(of("Ogre").phases.map(it => it.name), ["Phase 2", "Rage", "Last stand"], "the first is the one with the most hit points");
	assert.equal(hit(encounter, of("Ogre"), 18).phases, undefined);
	assert.deepEqual(hit(encounter, of("Ogre"), 12).phases, [{name: "Phase 2", note: "", hp: null}, {name: "Rage", note: "It attacks twice.", hp: null}]);
	assert.equal(of("Ogre").left, 29);
	hit(encounter, of("Ogre"), 20, {kind: "heal"});
	assert.equal(hit(encounter, of("Ogre"), 20).phases, undefined, "each begins only once");
	assert.deepEqual(hit(encounter, of("Ogre"), 40).phases.map(it => it.name), ["Last stand"]);
	assert.equal(of("Ogre").isDown, true);
	resetFight(encounter);
	assert.deepEqual(of("Ogre").phases.map(it => it.isBegun), [false, false, false]);
});

test("a phase can have hit points of its own, and the rest of the damage is gone", () => {
	const {encounter, of} = withPhases({name: "True form", at: 0, hp: 100}, {name: "Rage", at: 20});
	const {phases, isDown} = hit(encounter, of("Ogre"), 500);
	assert.deepEqual([phases.map(it => it.name), isDown], [["Rage", "True form"], false]);
	assert.deepEqual([of("Ogre").left, of("Ogre").hp], [100, 100]);
	assert.equal(hit(encounter, of("Ogre"), 100).isDown, true);
});

test("the DM begins a phase, or takes it back", () => {
	const {encounter, of} = withPhases({name: "Rage", at: 30});
	beginPhase(encounter, see(encounter), of("Ogre"));
	assert.deepEqual([of("Ogre").phases[0].isBegun, of("Ogre").left, encounter.log.at(-1).text], [true, 59, "begins Rage"]);
	leavePhase(encounter, of("Ogre"));
	assert.equal(of("Ogre").phases[0].isBegun, false);
	assert.deepEqual(readEncounter(JSON.parse(JSON.stringify(encounter))), encounter);
});

test("a mythic creature doesn't drop, and gets back what its trait says", () => {
	const {encounter, of} = start(["Red Greatwyrm|FTD"], ["Arasta|MOT"]);
	const wyrm = of("Red Greatwyrm");
	const [breath, resistance] = ["Breath Weapon", "Legendary Resistance"].map(it => partOf(wyrm, it).id);
	setUsed(encounter, wyrm.id, breath, 1);
	setUsed(encounter, wyrm.id, resistance, 2);
	const {phases, isDown} = hit(encounter, wyrm, 9999);
	assert.deepEqual([phases, isDown], [[{name: "Chromatic Awakening", note: "", hp: 425}], false]);
	assert.deepEqual([of("Red Greatwyrm").left, of("Red Greatwyrm").hp, of("Red Greatwyrm").used], [425, 425, {}]);
	hit(encounter, of("Arasta"), 9999);
	assert.deepEqual([of("Arasta").left, of("Arasta").hp], [200, 200]);
});

test("the books say how many hit points mythic creatures have then", async () => {
	await books.pLoadCreatures(null, {isAll: true});
	const all = books.creatures({isWithHidden: true}).filter(it => it.mythic?.length && !it._copy);
	const without = all.filter(it => !creatureOf(`${it.name}|${it.source}`).mythic).map(it => it.name);
	assert.ok(all.length > 20);
	assert.deepEqual(without, ["Tromokratis"], "its hearts have hit points of their own");
	assert.equal(creatureOf("Aku'mai|WoW").mythic.times, 2);
});

/* ----- Lairs ----- */

/** A dragon in its lair with 25 or the given initiative, and Mira with 10. */
function inLair (ref, initiative = 25) {
	const fight = start([ref]);
	const {encounter} = fight;
	const {name, id} = see(encounter).fighters.at(-1);
	moveToLair(encounter, see(encounter), id, true);
	setInitiative(encounter, see(encounter), {[id]: initiative, [fight.of("Mira").id]: 10, [fight.of("Tomas").id]: 5});
	startCombat(encounter, see(encounter));
	return {...fight, boss: () => fight.of(name), next: () => nextTurn(encounter, see(encounter)), turns: () => see(encounter).turns.map(it => it.name).join(", ")};
}

test("a lair has its turn on initiative 20, after everyone else with that", () => {
	const {encounter, boss, next, turns} = inLair("Adult Red Dragon|MM", 20);
	assert.equal(turns(), "Adult Red Dragon, Adult Red Dragon’s lair, Mira, Tomas");
	assert.equal(see(encounter).fighters.length, 3, "it isn't one of the fighters");
	assert.deepEqual(next(), ["Initiative 20: Adult Red Dragon’s lair can act."]);
	assert.equal(upNext(see(encounter)).name, "Mira");
	assert.equal(encounter.log.at(-1).turn.name, "Adult Red Dragon’s lair");
	hit(encounter, boss(), 999);
	next();
	next();
	next();
	assert.equal(see(encounter).current.name, "Mira", "when its owner is down, the lair is quiet");
});

test("a lair action waits for a round after it was used", () => {
	const {encounter, boss, next} = inLair("Adult Red Dragon|MM");
	const magma = () => partOf(boss(), "Magma erupts");
	assert.deepEqual([magma().save, magma().damage], [{ability: "dex", dc: 15, isHalf: true}, [{dice: "6d6", type: "fire"}]]);
	const costs = () => allCosts(costOf(boss(), magma()), magma().unit);
	next();
	spend(encounter, boss().id, costs());
	const can = () => canPay(boss(), costs());
	assert.equal(can(), false);
	for (let i = 0; i < 4; i++) next();
	assert.deepEqual([see(encounter).current.isLair, can()], [true, false], "not in the next round");
	for (let i = 0; i < 4; i++) next();
	assert.equal(can(), true);
	spend(encounter, boss().id, costs());
	endCombat(encounter, see(encounter));
	assert.deepEqual(boss().used, {});
});

test("leaving the lair, or the fight, in the turn of the lair goes on to the next", () => {
	for (const leave of [(it, id) => moveToLair(it, see(it), id, false), (it, id) => removeFighter(it, see(it), id), (it, id) => keepInReserve(it, see(it), id)]) {
		const {encounter, boss, next} = inLair("Adult Red Dragon|MM");
		next();
		leave(encounter, boss().id);
		assert.equal(see(encounter).current.name, "Mira");
	}
	const {encounter, boss, turns} = inLair("Adult Red Dragon|MM");
	removeFighter(encounter, see(encounter), boss().id);
	assert.equal(see(encounter).current.name, "Mira", "not the lair of who is gone");
	assert.equal(turns(), "Mira, Tomas");
});

test("newer creatures can do more in their lair", () => {
	const {encounter, of} = start(["Adult Red Dragon|XMM"]);
	const numbers = () => [of("Adult Red Dragon").legendary, partOf(of("Adult Red Dragon"), "Legendary Resistance").uses.max];
	assert.equal(canBeInLair(of("Adult Red Dragon")), true);
	assert.deepEqual(numbers(), [3, 3]);
	setInLair(encounter, of("Adult Red Dragon").id, true);
	assert.deepEqual(numbers(), [4, 4]);
	assert.equal(see(encounter).turns.length, 3, "it has no turn of its own then");
	assert.equal(canBeInLair(creatureOf("Goblin|MM")), false);
});

test("all lair actions of the books can be read", () => {
	const all = books.list("legendaryGroup", {isWithHidden: true}).filter(it => it.lairActions);
	assert.ok(all.length > 110);
	for (const group of all) {
		const {parts} = readLair(group);
		assert.ok(parts.length && parts.every(it => it.name && it.entries.every(Boolean)), group.name);
	}
});

/* ----- Death saves ----- */

test("death saves: damage is a failure, a critical hit two, and healing ends them", () => {
	const {encounter, of} = start(["Ogre|MM"]);
	const {death: none} = of("Mira");
	assert.equal(hit(encounter, of("Mira"), 35).isDown, true);
	assert.deepEqual(of("Mira").death, none, "dropping is not a failure yet");
	setDeath(encounter, see(encounter), of("Mira").id, "passed", 2);
	assert.equal(hit(encounter, of("Mira"), 3).isDead, undefined);
	assert.deepEqual(of("Mira").death, {passed: 2, failed: 1});
	hit(encounter, of("Mira"), 5, {kind: "heal"});
	assert.deepEqual([of("Mira").left, of("Mira").death], [5, none]);

	hit(encounter, of("Mira"), 6);
	setDeath(encounter, see(encounter), of("Mira").id, "passed", 3);
	assert.equal(of("Mira").isStable, true);
	const bite = {...rollFor({name: "Bite", hit: 5, damage: [{dice: "2", type: "piercing"}], kind: "damage"}), isCritical: true};
	applyRoll(encounter, see(encounter), bite, [newTarget(of("Mira").id)]);
	assert.deepEqual([of("Mira").isStable, of("Mira").death], [false, {passed: 0, failed: 2}]);
	assert.equal(hit(encounter, of("Mira"), 1).isDead, true);
	assert.deepEqual([of("Mira").isDead, hasTurn(of("Mira"))], [true, false]);
});

test("damage that is too much kills at once", () => {
	const {encounter, of} = start();
	assert.equal(hit(encounter, of("Mira"), 59).isDead, undefined);
	hit(encounter, of("Mira"), 99, {kind: "heal"});
	const {isDown, isDead} = hit(encounter, of("Mira"), 60); // 30 hit points, and 30 more
	assert.deepEqual([isDown, isDead], [true, true]);
});

test("whose turn it is hears about its death save", () => {
	const {encounter, of} = start(["Ogre|MM"]);
	setInitiative(encounter, see(encounter), {[of("Ogre").id]: 20, [of("Mira").id]: 10, [of("Tomas").id]: 5});
	startCombat(encounter, see(encounter));
	hit(encounter, of("Mira"), 30);
	assert.deepEqual(nextTurn(encounter, see(encounter)), ["Mira makes a death save."]);
	setDeath(encounter, see(encounter), of("Mira").id, "failed", 3);
	assert.equal(find(encounter, of("Mira").id).death.failed, 3);
	assert.equal(encounter.log.at(-1).text, "dies");
	nextTurn(encounter, see(encounter));
	nextTurn(encounter, see(encounter));
	nextTurn(encounter, see(encounter));
	assert.equal(see(encounter).current.name, "Tomas", "the dead have no turn");
});
