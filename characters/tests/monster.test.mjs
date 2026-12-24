import {addDefense, addPart, defensesOf, namePart, newEntry, removeDefense, removePart, setAbility, setArmor, setCasting, setHitPoints, setInitiativeBonus, setPartDamage, setPartEntries, setPartHit, setPartSave, setSavingThrow, setSkill, setSpeed, speedOf, splitName} from "../model/encounter/monster.js";
import {LEGENDARY, REACTION, allCosts, canPay, costOf, keyOfSpell, setUsed, spend, toggleReaction} from "../model/encounter/uses.js";
import {addCreatures, changeMonsters, duplicate, newEncounter, ofItsKind, readEncounter, rename} from "../model/encounter/encounter.js";
import {creatureOf, dice, getEntry, partOf, see, start} from "./fight.mjs";
import {endCombat, nextTurn, setInitiative, startCombat} from "../model/encounter/turns.js";
import {readRolls, setDamage, setHit, setSave, toTags, toWords} from "../model/creature-text.js";
import assert from "node:assert/strict";
import {books} from "./site.mjs";
import {readCreature} from "../model/creatures.js";
import {saveOf} from "../model/creatures.js";
import {spellAsPart} from "../model/monster-spells.js";
import {test} from "node:test";

/** Monsters that the DM changes, what they can only do so often, and their spells. */

/* ----- Changing them ----- */

/** A fight, and `change(name, fn)` for one in it. */
function startChanging (...kinds) {
	const out = start(...kinds);
	const change = (name, fn) => changeMonsters(out.encounter, [out.of(name).id], getEntry, fn);
	return {...out, change};
}

test("numbers that the DM sets, only for that one", () => {
	const {of, change} = startChanging(["Goblin|MM", 2]);
	change("Goblin 1", () => setHitPoints(20));
	change("Goblin 1", () => setArmor(17));
	change("Goblin 1", () => setInitiativeBonus(-1));
	change("Goblin 1", ent => setSpeed(ent, "fly", 40));
	const goblin = of("Goblin 1");
	assert.deepEqual([goblin.hp, goblin.ac, goblin.roll.bonus, goblin.isChanged], [20, 17, -1, true]);
	assert.deepEqual([of("Goblin 2").hp, of("Goblin 2").ac, of("Goblin 2").isChanged], [7, 15, false]);
	const {speed} = setSpeed(books.creature("Goblin|MM"), "fly", 40);
	assert.deepEqual([speedOf({speed}, "walk"), speedOf({speed}, "fly"), speedOf({speed}, "swim"), speedOf(setSpeed({speed}, "fly", 0), "fly")], [30, 40, null, null]);
});

test("a score takes its saving throw and skills along", () => {
	const {of, change} = startChanging(["Adult Red Dragon|MM"]);
	const before = of("Adult Red Dragon");
	change("Adult Red Dragon", ent => setAbility(ent, "wis", 19)); // from +1 to +4
	const now = of("Adult Red Dragon");
	assert.deepEqual([now.abilities.wis, saveOf(now, "wis") - saveOf(before, "wis"), now.skills.perception - before.skills.perception, now.skills.stealth - before.skills.stealth], [19, 3, 3, 0]);
	change("Adult Red Dragon", ent => setSavingThrow(ent, "wis", 9));
	change("Adult Red Dragon", ent => setSkill(ent, "arcana", 7));
	change("Adult Red Dragon", ent => setSkill(ent, "stealth", null));
	assert.deepEqual([saveOf(of("Adult Red Dragon"), "wis"), of("Adult Red Dragon").skills.arcana, of("Adult Red Dragon").skills.stealth], [9, 7, undefined]);
});

test("what is as in the book again is no change", () => {
	const {of, stored, change} = startChanging(["Goblin|MM"]);
	change("Goblin", ent => setAbility(ent, "dex", 18));
	assert.deepEqual(Object.keys(stored("Goblin").changes), ["dex", "skill"]);
	change("Goblin", ent => setAbility(ent, "dex", 14));
	assert.deepEqual([stored("Goblin").changes, of("Goblin").isChanged], [{}, false]);
});

test("resistances and the like", () => {
	const skeleton = books.creature("Skeleton|MM");
	assert.deepEqual(defensesOf(skeleton, "immune"), ["poison"]);
	const more = addDefense(skeleton, "immune", "cold");
	assert.deepEqual(readCreature({...skeleton, ...more}).defenses.immune.flatMap(it => it.types), ["poison", "cold"]);
	assert.deepEqual(removeDefense({...skeleton, ...more}, "immune", 0), {immune: ["cold"]});
	assert.deepEqual(defensesOf(books.creature("Fire Elemental|MM"), "resist"), ["bludgeoning, piercing, slashing from nonmagical attacks"]);
});

test("what it can do: numbers, name, text, and new things", () => {
	const {of, change} = startChanging(["Ogre|MM"]);
	const ogre = () => of("Ogre");
	const {at} = partOf(ogre(), "Greatclub");
	change("Ogre", ent => setPartHit(ent, at, 9));
	change("Ogre", ent => setPartDamage(ent, at, 0, {dice: "4d8 + 4", type: "bludgeoning"}));
	change("Ogre", ent => setPartDamage(ent, at, 1, {dice: "2d6", type: "fire"}));
	assert.deepEqual([partOf(ogre(), "Greatclub").hit, partOf(ogre(), "Greatclub").damage], [9, [{dice: "4d8 + 4", type: "bludgeoning"}, {dice: "2d6", type: "fire"}]]);
	assert.match(toWords(partOf(ogre(), "Greatclub").entries[0]), /\+9 to hit.*22 \(4d8 \+ 4\) bludgeoning damage plus 7 \(2d6\) fire damage/);
	change("Ogre", ent => setPartDamage(ent, at, 1, null));
	assert.equal(partOf(ogre(), "Greatclub").damage.length, 1);

	change("Ogre", ent => addPart(ent, "action", "New action"));
	const added = partOf(ogre(), "New action").at;
	change("Ogre", ent => namePart(ent, added, "Stomp", "Recharge 5–6"));
	change("Ogre", ent => setPartDamage(ent, added, 0, {dice: "3d6", type: "force"}));
	change("Ogre", ent => setPartSave(ent, added, {ability: "dex", dc: 14}));
	const stomp = partOf(ogre(), "Stomp");
	assert.deepEqual([stomp.name, stomp.uses, stomp.damage, stomp.save], ["Stomp (Recharge 5–6)", {max: 1, per: "recharge", from: 5}, [{dice: "3d6", type: "force"}], {ability: "dex", dc: 14}]);
	change("Ogre", ent => setPartEntries(ent, added, [toTags("Melee Weapon Attack: +6 to hit, reach 5 ft. Hit: 10 (3d6) force damage.")]));
	assert.deepEqual([partOf(ogre(), "Stomp").hit, partOf(ogre(), "Stomp").damage], [6, [{dice: "3d6", type: "force"}]]);
	change("Ogre", ent => removePart(ent, at));
	assert.equal(partOf(ogre(), "Greatclub"), undefined);
	change("Ogre", ent => setPartHit(ent, ["action", 9], 3)); // another of its kind may not have it
	assert.deepEqual(ogre().parts.map(it => it.name), ["Javelin", "Stomp (Recharge 5–6)"]);
});

test("how often something can be used is split from its name", () => {
	assert.deepEqual(splitName("Fire Breath (Recharge 5–6)"), ["Fire Breath", "Recharge 5–6"]);
	assert.deepEqual(splitName("Wing Attack (Costs 2 Actions)"), ["Wing Attack", "Costs 2 Actions"]);
	assert.deepEqual(splitName("Bite (Wolf Form Only)"), ["Bite (Wolf Form Only)", ""]);
});

test("changed ones can be duplicated, for more of the same", () => {
	const {encounter, of, stored, change, names} = startChanging(["Goblin|MM", 2]);
	change("Goblin 2", () => setHitPoints(30));
	rename(encounter, stored("Goblin 2").id, "Goblin Chief");
	stored("Goblin Chief").damage = 12;
	duplicate(encounter, stored("Goblin Chief").id, 2);
	assert.equal(names(), "Mira, Tomas, Goblin, Goblin Chief 1, Goblin Chief 2, Goblin Chief 3");
	assert.deepEqual([of("Goblin Chief 3").hp, of("Goblin Chief 3").left, of("Goblin").hp], [30, 30, 7]);
	// All of them, or only one: a change of one leaves the others
	changeMonsters(encounter, ofItsKind(encounter, stored("Goblin Chief 1")).map(it => it.id), getEntry, () => setArmor(18));
	change("Goblin Chief 1", () => setArmor(10));
	assert.deepEqual(["Goblin Chief 1", "Goblin Chief 2", "Goblin Chief 3", "Goblin"].map(it => of(it).ac), [10, 18, 18, 15]);
	rename(encounter, stored("Goblin Chief 1").id, null);
	assert.equal(of("Goblin 2").hp, 30);
});

test("one that isn't in the books", () => {
	const encounter = newEncounter();
	addCreatures(encounter, {own: newEntry({name: "Wall", hp: 40, ac: 5, initiative: -5}), count: 2});
	const [wall, other] = see(encounter).fighters;
	assert.deepEqual([wall.name, wall.hp, wall.ac, wall.roll.bonus, wall.parts, other.name], ["Wall 1", 40, 5, -5, [], "Wall 2"]);
});

test("encounters of the first version still open", () => {
	const {encounter} = start(["Goblin|MM"]);
	const old = JSON.parse(JSON.stringify(encounter));
	Object.assign(old.fighters.at(-1), {changes: {hp: 12, ac: 13}, used: undefined});
	old.fighters.push({...old.fighters.at(-1), id: "wall", ref: null, changes: {}, own: {name: "Wall", hp: 40, ac: 5, initiative: {bonus: 2, mode: null}, parts: [], abilities: {}}});
	const {fighters} = see(readEncounter(old));
	assert.deepEqual(fighters.filter(it => !it.hero).map(({name, hp, ac, roll}) => [name, hp, ac, roll.bonus]), [["Goblin", 12, 13, 2], ["Wall", 40, 5, 2]]);
});

test("every number of every creature can be changed, and only that one", () => {
	let count = 0;
	for (const ent of books.creatures()) {
		for (const {name, entries, hit, damage, save, unit, like} of readCreature(ent).parts) {
			if (unit === "passive" || like) continue;
			const where = `${ent.name}|${ent.source}: ${name}`;
			const rest = ({hit: _, damage: _2, save: _3, ...more}) => more;
			const check = (now, expected) => { count++; assert.deepEqual([now.hit, now.damage, now.save && [now.save.ability, now.save.dc]], expected, where); assert.deepEqual(rest(now), {}, where); };
			const saveNow = save && [save.ability, save.dc];
			if (hit != null) check(readRolls(setHit(entries, 27)), [27, damage, saveNow]);
			if (save) check(readRolls(setSave(entries, {ability: "wis", dc: 27})), [hit, damage, ["wis", 27]]);
			damage?.forEach((it, i) => check(readRolls(setDamage(entries, i, {dice: "9d9 + 9", type: it.type})), [hit, damage.with(i, {dice: "9d9 + 9", type: it.type}), saveNow]));
		}
	}
	assert.ok(count > 1000, `${count}`);
});

/* ----- What it can only do so often ----- */

test("legendary actions, by what they cost, come back on its turn", () => {
	const {encounter, of} = start(["Adult Red Dragon|MM"]);
	const dragon = () => of("Adult Red Dragon");
	const wing = costOf(dragon(), partOf(dragon(), "Wing Attack"));
	assert.deepEqual(wing, {key: LEGENDARY, max: 3, by: 2});
	assert.equal(costOf(dragon(), partOf(dragon(), "Bite")), null);
	spend(encounter, dragon().id, [wing]);
	spend(encounter, dragon().id, [wing]);
	assert.equal(dragon().used[LEGENDARY], 3, "never more than there are");
	setInitiative(encounter, see(encounter), {[of("Mira").id]: 20, [dragon().id]: 10});
	assert.deepEqual(startCombat(encounter, see(encounter)), []);
	nextTurn(encounter, see(encounter));
	assert.deepEqual(dragon().used, {});
});

test("everyone has a reaction until their next turn", () => {
	const {encounter, of} = start(["Knight|MM"]);
	const has = name => !of(name).used[REACTION];
	setInitiative(encounter, see(encounter), {[of("Knight").id]: 20, [of("Mira").id]: 10, [of("Tomas").id]: 5});
	startCombat(encounter, see(encounter));
	const parry = partOf(of("Knight"), "Parry");
	const costs = allCosts(costOf(of("Knight"), parry), parry.unit);
	assert.ok(canPay(of("Knight"), costs));
	spend(encounter, of("Knight").id, costs);
	assert.ok(!canPay(of("Knight"), costs));
	toggleReaction(encounter, see(encounter), of("Mira"));
	assert.deepEqual([has("Knight"), has("Mira"), has("Tomas"), encounter.log.at(-1).text], [false, false, true, "uses a reaction"]);
	nextTurn(encounter, see(encounter));
	assert.deepEqual([has("Knight"), has("Mira")], [false, true], "Mira's turn begins");
	toggleReaction(encounter, see(encounter), of("Knight"));
	assert.deepEqual([has("Knight"), encounter.log.at(-1).text], [true, "has a reaction again"]);
	toggleReaction(encounter, see(encounter), of("Knight"));
	endCombat(encounter, see(encounter));
	assert.ok(has("Knight"));
});

test("what recharges is rolled for on its turn, and goes in the log", () => {
	const {encounter, of} = start(["Adult Red Dragon|MM"]);
	const dragon = () => of("Adult Red Dragon");
	const breath = partOf(dragon(), "Fire Breath");
	const resistance = partOf(dragon(), "Legendary Resistance");
	spend(encounter, dragon().id, [costOf(dragon(), breath)]);
	spend(encounter, dragon().id, [costOf(dragon(), resistance)]);
	setInitiative(encounter, see(encounter), {[dragon().id]: 10});
	assert.deepEqual(startCombat(encounter, see(encounter), {random: dice(6, [4])}), ["Adult Red Dragon: Fire Breath isn't back yet (4)."]);
	assert.equal(dragon().used[breath.id], 1);
	setUsed(encounter, of("Mira").id, "x", 0);
	const {current} = see(encounter);
	do nextTurn(encounter, see(encounter), {random: dice(6, [5])}); while (see(encounter).current.id !== current.id);
	assert.deepEqual(dragon().used, {[resistance.id]: 1}, "3/Day stays spent");
	assert.deepEqual(encounter.log.flatMap(it => it.text ?? []), ["Fire Breath isn't back yet (4)", "Fire Breath is back (5)"]);
});

test("a legendary action that is an attack rolls like it", () => {
	const lich = creatureOf("Lich|MM").parts.filter(it => it.name.startsWith("Paralyzing Touch"));
	assert.deepEqual(lich.map(it => [it.unit, it.hit, it.save?.dc, it.damage?.[0].dice]), [["action", 12, 18, "3d6"], ["other", 12, 18, "3d6"]], "it uses its Paralyzing Touch");
	const {parts} = creatureOf("Adult Red Dragon|MM");
	const [tail, own] = [parts.find(it => it.name === "Tail Attack"), parts.find(it => it.name === "Tail")];
	assert.deepEqual([tail.like, tail.hit, tail.damage], ["Tail", own.hit, own.damage]);
	assert.equal(parts.find(it => it.name === "Detect").hit, undefined);
});

/* ----- Spells ----- */

const spellOf = (creature, name) => {
	const part = creature.parts.find(it => it.spells);
	const group = part.spells.groups.find(it => it.spells.some(({ref}) => ref?.startsWith(`${name}|`)));
	const spell = group.spells.find(({ref}) => ref?.startsWith(`${name}|`));
	const at = level => spellAsPart(books.get("spell", spell.ref), {casting: part.spells.casting, id: "", level: level ?? spell.level ?? (group.level || undefined)});
	return {part, group, spell, at};
};

test("spells of a monster: slots, daily uses, and what they roll", () => {
	const mage = creatureOf("Mage|MM");
	const fireball = spellOf(mage, "fireball");
	assert.deepEqual([fireball.group.label, fireball.group.max, fireball.group.isEach], ["3rd level", 3, false]);
	assert.deepEqual([fireball.at().damage, fireball.at().save, fireball.at().hit], [[{dice: "8d6", type: "fire"}], {ability: "dex", dc: 14, isHalf: true}, null]);
	assert.deepEqual(fireball.at(5).damage, [{dice: "10d6", type: "fire"}]);
	const bolt = spellOf(mage, "fire bolt");
	assert.deepEqual([bolt.at().hit, bolt.at().damage, bolt.group.max], [6, [{dice: "2d10", type: "fire"}], null], "cantrips grow with its level");
	assert.equal(keyOfSpell(fireball.part, fireball.group, fireball.spell), keyOfSpell(fireball.part, fireball.group, fireball.group.spells[0]), "the slots are for all of them");

	const missile = spellOf(mage, "magic missile");
	assert.deepEqual([missile.at().damage[0].dice, missile.at(3).damage[0].dice], ["3d4 + 3", "5d4 + 5"], "darts always hit, so they are rolled together");

	const drow = creatureOf("Drow Mage|MM").parts.filter(it => it.spells).flatMap(it => it.spells.groups);
	assert.ok(drow.some(it => it.label === "1/day each" && it.isEach && it.max === 1));
});

test("its save DC and bonus to hit can be changed", () => {
	const mage = books.creature("Mage|MM");
	const {at} = readCreature(mage).parts.find(it => it.spells);
	const changed = readCreature({...mage, ...setCasting(mage, at, {dc: 19, attack: 11})});
	assert.equal(spellOf(changed, "fireball").at().save.dc, 19);
	assert.equal(spellOf(changed, "fire bolt").at().hit, 11);
});
