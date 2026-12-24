import {addCreatures, newEncounter, readEncounter} from "../model/encounter/encounter.js";
import {addParty} from "../model/encounter/party.js";
import {applyRoll, damageOf, defenseFor, newTarget, outcomeOf, readDiceTyped, readHit, readTyped, rollAgain, rollFor} from "../model/encounter/outcome.js";
import {endCombat, moveBefore, nextTurn, previousTurn, removeFighter, rollInitiative, setInitiative, startCombat, upNext} from "../model/encounter/turns.js";
import {creatureOf, dice, getCreature, partOf, party, see, start} from "./fight.mjs";
import assert from "node:assert/strict";
import {books} from "./site.mjs";
import {buildEncounter} from "../model/encounter/build.js";
import {keepHarmless, logEvent, logRoll} from "../model/encounter/log.js";
import {readCreature} from "../model/creatures.js";
import {rollTwice} from "../model/dice.js";
import {test} from "node:test";

/* ----- Who is in it ----- */

test("several of a kind have numbers, and keep them", () => {
	const {encounter, names, of} = start(["Goblin|MM", 3], ["Ogre|MM"]);
	assert.equal(names(), "Mira, Tomas, Goblin 1, Goblin 2, Goblin 3, Ogre");
	removeFighter(encounter, see(encounter), of("Goblin 1").id);
	addCreatures(encounter, {ref: "Goblin|MM"});
	assert.equal(names(), "Mira, Tomas, Goblin 2, Goblin 3, Ogre, Goblin 4");
	assert.equal(see(encounter).title, "2 characters · 3 × Goblin, Ogre");
});

test("the party comes once, and its numbers follow the party", () => {
	const {encounter, of} = start();
	assert.equal(addParty(encounter, party).length, 0);
	assert.equal(of("Mira").ac, 16);
	const later = {...party, members: [{...party.members[0], ac: 19}]};
	const {fighters} = buildEncounter(encounter, {getCreature, party: later});
	assert.equal(fighters.find(it => it.name === "Mira").ac, 19);
	assert.equal(fighters.find(it => it.name === "Tomas").ac, 18, "who left the party still has the numbers from before");
});

test("a creature that is gone from the books still has its place", () => {
	const {of} = start(["Nobody Knows|XYZ"]);
	assert.equal(of("Nobody Knows").isMissing, true);
});

test("a file is checked and brought up to date", () => {
	const {encounter} = start(["Goblin|MM"]);
	assert.deepEqual(readEncounter(JSON.parse(JSON.stringify(encounter))), encounter);
	assert.throws(() => readEncounter({type: "faleria-character"}), /isn't a Faleria encounter/);
	assert.throws(() => readEncounter({...encounter, version: 99}), /newer version/);
});

/* ----- Turns ----- */

test("initiative: a kind shares its roll, or each has its own", () => {
	const {encounter, of} = start(["Goblin|MM", 2], ["Ogre|MM"]);
	const numbers = rollInitiative(encounter, see(encounter), {random: dice(20, [11, 7])});
	assert.deepEqual([of("Goblin 1"), of("Goblin 2"), of("Ogre"), of("Mira")].map(it => numbers[it.id]), [13, 13, 6, undefined]); // goblins have +2, ogres −1
	encounter.settings.isRolledAlone = true;
	const alone = rollInitiative(encounter, see(encounter), {random: dice(20, [11, 7, 3])});
	assert.deepEqual([of("Goblin 1"), of("Goblin 2"), of("Ogre")].map(it => alone[it.id]), [13, 9, 2]);
	encounter.settings.isRolledAlone = false;
	setInitiative(encounter, see(encounter), numbers);
	addCreatures(encounter, {ref: "Goblin|MM"});
	assert.deepEqual(rollInitiative(encounter, see(encounter)), {[of("Goblin 3").id]: 13}, "one that comes later joins its kind");
});

test("newer creatures add their proficiency to initiative", () => {
	assert.deepEqual(creatureOf("Goblin Warrior|XMM").initiative, {bonus: 2, mode: null});
	assert.deepEqual(creatureOf("Adult Red Dragon|XMM").initiative, {bonus: 12, mode: null});
	assert.deepEqual(creatureOf("Adult Red Dragon|MM").initiative, {bonus: 0, mode: null});
});

/** A combat with this order: Mira 18, Goblin 1 and Goblin 2 13, Tomas 9 */
function fight () {
	const out = start(["Goblin|MM", 2]);
	const {encounter, of} = out;
	setInitiative(encounter, see(encounter), {[of("Mira").id]: 18, [of("Goblin 1").id]: 13, [of("Goblin 2").id]: 13, [of("Tomas").id]: 9});
	startCombat(encounter, see(encounter));
	const at = () => { const {current} = see(encounter); return `${encounter.combat.round} ${current.name}`; };
	return {...out, at, next: () => nextTurn(encounter, see(encounter)), previous: () => previousTurn(encounter, see(encounter))};
}

test("turns go round, and back", () => {
	const {names, at, next, previous} = fight();
	assert.equal(names(), "Mira, Goblin 1, Goblin 2, Tomas");
	assert.equal(at(), "1 Mira");
	previous();
	assert.equal(at(), "1 Mira", "there is nothing before the first turn");
	for (const it of ["1 Goblin 1", "1 Goblin 2", "1 Tomas", "2 Mira"]) { next(); assert.equal(at(), it); }
	previous();
	assert.equal(at(), "1 Tomas");
});

test("enemies that are down are skipped, characters aren't", () => {
	const {stored, at, next} = fight();
	stored("Goblin 1").damage = 99;
	stored("Tomas").damage = 99;
	for (const it of ["1 Goblin 2", "1 Tomas", "2 Mira"]) { next(); assert.equal(at(), it); }
});

test("one can be put elsewhere in the order", () => {
	const {encounter, names, of} = fight();
	const move = (name, before) => moveBefore(encounter, see(encounter), of(name).id, before && of(before).id);
	move("Tomas", "Goblin 2");
	assert.equal(names(), "Mira, Goblin 1, Tomas, Goblin 2");
	assert.equal(of("Tomas").initiative, 13);
	move("Goblin 1", "Mira");
	assert.equal(names(), "Goblin 1, Mira, Tomas, Goblin 2");
	assert.equal(of("Goblin 1").initiative, 18);
	move("Goblin 1", null);
	assert.equal(names(), "Mira, Tomas, Goblin 2, Goblin 1");
	move("Goblin 1", null);
	assert.equal(names(), "Mira, Tomas, Goblin 2, Goblin 1");
});

test("whose turn it is can leave", () => {
	const {encounter, at, next, of} = fight();
	next();
	removeFighter(encounter, see(encounter), of("Goblin 1").id);
	assert.equal(at(), "1 Goblin 2");
	endCombat(encounter, see(encounter));
	assert.equal(encounter.combat, null);
	assert.ok(encounter.fighters.every(it => it.initiative === null));
});

/* ----- Rolls ----- */

test("an attack: to hit, damage of each type, and what comes on top with a critical hit", () => {
	const dragon = creatureOf("Adult Red Dragon|MM");
	const roll = rollFor(dragon.parts.find(it => it.name === "Bite"), {random: dice(20, [9, 20])});
	assert.equal(readHit(roll).total, 9 + 14);
	assert.deepEqual(damageOf(roll).map(it => [it.type, it.rolls.length, it.plus]), [["piercing", 2, 8], ["fire", 2, 0]]);
	assert.deepEqual(damageOf(roll, true).map(it => [it.type, it.rolls.length, it.plus]), [["piercing", 4, 8], ["fire", 4, 0]]);
	const [better, worse] = ["Advantage", "Disadvantage"].map(mode => readHit({...roll, hit: {...roll.hit, mode}}));
	assert.deepEqual([better.kept.value, better.isCritical, worse.kept.value], [20, true, 9], "it can be chosen after the roll, with the same dice");
});

test("hit, miss, a natural 1 and a natural 20", () => {
	const {of} = start(["Goblin|MM"]);
	const verdict = (value, bonus, name = "Goblin") => outcomeOf(rollFor({name: "", hit: bonus, damage: [{dice: "4", type: null}]}, {random: dice(20, [value])}), of(name), newTarget("")).verdict;
	assert.deepEqual([verdict(11, 4), verdict(10, 4), verdict(1, 30), verdict(20, -9)], ["hit", "miss", "miss", "critical"]); // a goblin has 15
	assert.equal(verdict(11, 4, "Mira"), "miss");
});

/** A roll for a fixed amount. */
const fixed = (amount, type, more = {}) => ({...rollFor({name: "", damage: [{dice: `${amount}`, type}]}), ...more});
const after = (roll, fighter, target = {}) => outcomeOf(roll, fighter, {die: 10, ...target}).amount;

test("a save: monsters roll, for characters the DM says it", () => {
	const {of} = start(["Goblin|MM"]);
	const roll = fixed(21, "fire", {save: {ability: "dex", dc: 13, isHalf: true}});
	const goblin = of("Goblin"); // Dexterity +2
	assert.deepEqual([10, 11].map(die => outcomeOf(roll, goblin, {die})).map(it => [it.save, it.verdict, it.amount]), [[12, "failed", 21], [13, "saved", 10]]);
	assert.deepEqual([null, "saved", "failed"].map(verdict => outcomeOf(roll, of("Mira"), {die: 1, verdict}).amount), [null, 10, 21]);
	assert.equal(after({...roll, save: {...roll.save, isHalf: false}}, goblin, {die: 20}), 0);
});

test("resistances, immunities and vulnerabilities, and the DM's own word", () => {
	const {of} = start(["Skeleton|MM"], ["Adult Red Dragon|MM"], ["Young Red Dragon|MM"], ["Fire Elemental|MM"]);
	const [skeleton, dragon, elemental] = ["Skeleton", "Adult Red Dragon", "Fire Elemental"].map(of);
	assert.equal(after(fixed(9, "bludgeoning"), skeleton), 18);
	assert.equal(after(fixed(9, "poison"), skeleton), 0);
	assert.equal(after(fixed(30, "fire"), dragon), 0);
	assert.equal(after(fixed(30, "fire"), dragon, {share: 1}), 30);
	assert.equal(after(fixed(9, "slashing"), elemental), 9, "only against nonmagical attacks: the DM decides");
	assert.deepEqual(outcomeOf(fixed(9, "slashing"), elemental, {die: 1}).notes, ["Resistant to slashing from nonmagical attacks"]);
	assert.equal(after(fixed(9, "slashing"), elemental, {share: 0.5}), 4);
	assert.equal(defenseFor(of("Mira"), "fire").factor, 1);
	const half = fixed(21, "cold", {save: {ability: "con", dc: 99, isHalf: true}});
	assert.equal(after(half, {...skeleton, defenses: {resist: [{types: ["cold"], note: ""}], immune: [], vulnerable: []}}, {verdict: "saved"}), 5, "both halves are rounded down");
});

test("what it does to them: temporary hit points first, and never more than there is", () => {
	const {encounter, stored, of} = start(["Ogre|MM", 2]);
	const apply = (roll, ...names) => applyRoll(encounter, see(encounter), roll, names.map(name => newTarget(of(name).id)));
	apply(fixed(10, null, {kind: "temp"}), "Mira");
	apply(fixed(6, null, {kind: "temp"}), "Mira");
	assert.equal(of("Mira").temp, 10);
	apply(fixed(14, null), "Mira", "Ogre 1", "Ogre 2");
	assert.deepEqual([of("Mira").temp, of("Mira").left, of("Ogre 1").left, of("Ogre 2").left], [0, 26, 45, 45]);
	apply(fixed(100, null), "Ogre 1");
	assert.deepEqual([of("Ogre 1").left, of("Ogre 1").isDown, stored("Ogre 1").damage], [0, true, 59]);
	apply(fixed(5, null, {kind: "heal"}), "Ogre 1", "Mira");
	assert.deepEqual([of("Ogre 1").left, of("Mira").left], [5, 30]);
});

test("numbers and dice that the DM types", () => {
	assert.deepEqual(["14", "3d6", "2d6+3", " 7 ", "d8"].map(it => readTyped(it)?.dice), ["14", "3d6", "2d6 + 3", "7", "1d8"]);
	assert.deepEqual(["14 fire", "14fi", "2d6 + 1 COLD", "5 th"].map(it => Object.values(readTyped(it)).join(" ")), ["14 fire", "14 fire", "2d6 + 1 cold", "5 thunder"]);
	assert.deepEqual(["", "fire", "0", "3x6", "+", "14 p", "14 sweets"].map(readTyped), [null, null, null, null, null, null, null]);
});

test("dice for anything, with advantage if the DM says so", () => {
	assert.deepEqual(readDiceTyped("2d6+3 cold"), [{name: "2d6 + 3", damage: [{dice: "2d6 + 3", type: "cold"}], isFree: true}, {mode: null}]);
	assert.deepEqual(readDiceTyped("d20 + 5 adv"), [{name: "d20 + 5", hit: 5, kind: "check"}, {mode: "Advantage"}]);
	assert.deepEqual(readDiceTyped("d20-1"), [{name: "d20 - 1", hit: -1, kind: "check"}, {mode: null}]);
	assert.deepEqual(readDiceTyped("1d20 + 1d4 dis")[1], {mode: "Disadvantage"});
	assert.deepEqual(readDiceTyped("d100")[0].damage, [{dice: "1d100", type: null}]);
	for (const txt of ["14", "The bridge breaks", "3 dead goblins", ""]) assert.equal(readDiceTyped(txt), null, txt);
});

/** What counts, and in brackets what doesn't: "17 (4) 3" */
const say = ({rolls}) => rolls.map(it => it.isDropped ? `(${it.value})` : it.value).join(" ");

test("any dice can be rolled twice: only the d20 if there is one, or else all together", () => {
	assert.equal(say(rollTwice("2d6 + 3", "Advantage", {random: dice(6, [1, 2, 5, 6])})), "(1) (2) 5 6");
	assert.equal(rollTwice("2d6 + 3", "Advantage", {random: dice(6, [1, 2, 5, 6])}).total, 14);
	assert.equal(say(rollTwice("2d6", "Disadvantage", {random: dice(6, [1, 2, 5, 6])})), "1 2 (5) (6)");
	assert.equal(say(rollTwice("1d6", "Advantage", {random: dice(6, [4, 4])})), "4 (4)", "one of them counts, also when they are the same");
	assert.equal(say(rollTwice("1d20 + 1d20", "Advantage", {random: dice(20, [3, 18, 12, 5])})), "(3) 12 18 (5)");
	const roll = rollFor(...readDiceTyped("1d6 + 2 adv").map((it, i) => i ? {...it, random: dice(6, [2, 5])} : it));
	assert.deepEqual([damageOf(roll)[0].amount, roll.mode, rollAgain(roll).mode, rollAgain(roll, {mode: "Disadvantage"}).mode], [7, "Advantage", "Advantage", "Disadvantage"]);
	const breath = partOf(start(["Adult Red Dragon|MM"]).of("Adult Red Dragon"), "Fire Breath");
	assert.ok(rollFor(breath, {mode: "Advantage"}).damage[0].rolls.every(it => !it.isDropped), "not the damage of a monster");
});

/* ----- The log ----- */

test("the log says whose turn it was, who did it, and what came of it", () => {
	const {encounter, of} = start(["Goblin|MM", 2]);
	setInitiative(encounter, see(encounter), {[of("Mira").id]: 1});
	const goblin = of("Goblin 1");
	setInitiative(encounter, see(encounter), {[goblin.id]: 15});
	startCombat(encounter, see(encounter));
	const roll = rollFor(partOf(goblin, "Scimitar"), {by: goblin.id, random: dice(20, [15, 15])});
	logRoll(encounter, see(encounter), roll);
	assert.equal(encounter.log.length, 2, "the turn, and the roll");
	const table = see(encounter);
	logRoll(encounter, table, roll, applyRoll(encounter, table, roll, [newTarget(of("Mira").id)]));
	const [turn, entry, ...others] = encounter.log;
	assert.deepEqual([turn.isTurn, turn.round, turn.turn.name], [true, 1, "Goblin 1"]);
	assert.equal(others.length, 0, "a roll has one entry, also once it has a target");
	assert.deepEqual([entry.round, entry.turn.name, entry.by.name, entry.roll.name], [1, "Goblin 1", "Goblin 1", "Scimitar"]);
	assert.deepEqual([entry.results[0].name, entry.results[0].verdict, entry.results[0].amount], ["Mira", "hit", 30 - of("Mira").left]);
	const again = rollAgain(roll);
	assert.deepEqual([again.name, again.hit.bonus, again.damage[0].dice, again.by], [roll.name, roll.hit.bonus, roll.damage[0].dice, goblin.id]);
	assert.notEqual(again.id, roll.id);
});

test("each turn is in the log, also if nothing happens in it, and going back takes that away again", () => {
	const {encounter, next, previous} = fight();
	const log = () => encounter.log.map(it => it.isTurn ? `${it.round} ${it.turn.name}` : it.text).join(", ");
	next();
	next();
	assert.equal(log(), "1 Mira, 1 Goblin 1, 1 Goblin 2");
	previous();
	assert.equal(log(), "1 Mira, 1 Goblin 1");
	logEvent(encounter, see(encounter), "hides");
	next();
	logEvent(encounter, see(encounter), "waits");
	previous();
	assert.equal(log(), "1 Mira, 1 Goblin 1, hides, 1 Goblin 2, waits, 1 Goblin 1");
	next();
	previous();
	assert.equal(log(), "1 Mira, 1 Goblin 1, hides, 1 Goblin 2, waits, 1 Goblin 1");
});

test("who is next, without those that are down", () => {
	const {encounter, stored} = fight();
	const next = () => upNext(see(encounter))?.name ?? null;
	assert.equal(next(), "Goblin 1");
	stored("Goblin 1").damage = 99;
	assert.equal(next(), "Goblin 2");
	encounter.fighters = [stored("Mira")];
	assert.equal(next(), null, "nobody else");
	encounter.combat = null;
	assert.equal(next(), null);
});

test("whoever drops to 0 hit points is said to be down, once", () => {
	const {encounter, of} = start(["Goblin|MM"]);
	const hit = () => { const table = see(encounter); return applyRoll(encounter, table, rollFor({name: "Damage", damage: [{dice: "30", type: null}]}), [newTarget(of("Goblin").id)])[0]; };
	assert.equal(hit().isDown, true);
	assert.equal(hit().isDown, false);
});

test("undo keeps what changed nothing: dice, and the DM's notes", () => {
	const {encounter, of} = start(["Goblin|MM"]);
	const table = see(encounter);
	const write = (name, results) => { const roll = rollFor({name}); logRoll(encounter, table, roll, results); return roll; };
	write("before");
	const before = structuredClone(encounter.log);
	write("a hit", [{id: of("Goblin").id, name: "Goblin", amount: 3}]);
	write("dice");
	logEvent(encounter, table, "The fight ends");
	logEvent(encounter, table, "The bridge breaks", {isNote: true});
	assert.deepEqual(keepHarmless(before, encounter.log).map(it => it.roll?.name ?? it.text), ["before", "dice", "The bridge breaks"]);
	assert.deepEqual(keepHarmless([], []), []);
});

test("a long log drops what is oldest", () => {
	const {encounter} = start();
	for (let i = 0; i < 800; i++) logEvent(encounter, see(encounter), `${i}`);
	assert.equal(encounter.log.at(-1).text, "799");
	assert.ok(encounter.log.length <= 600);
});

test("names say how something comes back", () => {
	const dragon = creatureOf("Adult Red Dragon|MM");
	assert.ok(partOf(dragon, "Fire Breath").name === "Fire Breath (Recharge 5–6)");
	assert.deepEqual(books.creatures({isWithHidden: true}).flatMap(it => readCreature(it).parts).map(it => it.name).filter(it => /[{}@|]/.test(it)), []);
});

/* ----- All creatures ----- */

test("every creature of all books can be played, and nearly all attacks and saves can be read", async () => {
	await books.pLoadCreatures(null, {isAll: true});
	const all = books.creatures({isWithHidden: true});
	assert.ok(all.length > 4600);
	const count = {attacks: 0, hits: 0, damages: 0, saves: 0, dcs: 0};
	for (const ent of all) {
		const encounter = newEncounter();
		addCreatures(encounter, {ref: `${ent.name}|${ent.source}`, count: 1});
		const creature = readCreature(ent);
		const {fighters: [it]} = buildEncounter(encounter, {getCreature: () => creature});
		const name = `${ent.name}|${ent.source}`;
		assert.ok(Number.isFinite(it.ac) && it.ac >= 0 && it.hp > 0 && Number.isFinite(it.roll.bonus), name);
		assert.equal(new Set(it.parts.map(own => own.id)).size, it.parts.length, name);
		for (const own of it.parts) {
			if (own.unit === "passive" || own.entries[0]?.type === "spellcasting") continue;
			const txt = JSON.stringify(own.entries);
			if (/\{@atkr? /.test(txt)) {
				count.attacks++;
				count.hits += own.hit != null;
				count.damages += !!own.damage;
			} else if (/\{@dc \d+/.test(txt) && /sav(?:e|ing)|actSave/.test(txt)) {
				count.saves++;
				count.dcs += !!own.save;
			}
			const {damage} = rollFor(own);
			assert.ok(damage.every(({plus, rolls}) => Number.isFinite(plus) && rolls.every(die => die.value)), `${name}: ${own.name}`);
		}
	}
	assert.ok(count.hits / count.attacks > 0.98, `to hit: ${count.hits} of ${count.attacks}`);
	assert.ok(count.damages / count.attacks > 0.99, `damage: ${count.damages} of ${count.attacks}`);
	assert.ok(count.dcs / count.saves > 0.98, `saves: ${count.dcs} of ${count.saves}`);
});
