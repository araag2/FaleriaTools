import {applyFeature, canUse, enterCombat, isRenewing, leftOf, setUsed, takeForm} from "../model/play.js";
import {make, sheetOf, worn} from "./help.mjs";
import assert from "node:assert/strict";
import {books} from "./site.mjs";
import {endCombat} from "../model/round.js";
import {readCreature} from "../model/creatures.js";
import {readSpellDice, bonusesOn} from "../model/spellcasting.js";
import {test} from "node:test";

/** What the features of subclasses, the feats and the maneuvers do. The numbers are worked out by hand from the books. */

const SCORES = [16, 14, 14, 14, 16, 18];
const of = (cls, level, subclass, picks = {}, more = {}) => make({levels: {[cls]: level}, scores: SCORES, ...more, picks: {[`class/${cls}/subclass`]: [subclass], ...picks}});
const feature = (character, name) => {
	const found = sheetOf(character).features.find(it => it.name === name);
	assert.ok(found, `${name} should be there`);
	return found;
};
const use = (character, name) => applyFeature(character, sheetOf(character), feature(character, name));
const left = (character, name) => leftOf(character, sheetOf(character), sheetOf(character).resources.find(it => it.name === name).id);
const empty = (character, name) => { const pool = sheetOf(character).resources.find(it => it.name === name); setUsed(character, pool, pool.max); };
const resists = character => sheetOf(character).grants.filter(it => it.kind === "resist").map(it => it.name).sort();
const spellDice = (character, name, slot) => {
	const {spellcasting, level, abilities} = sheetOf(character);
	const spell = books.get("spell", name);
	const [source] = spellcasting.sources;
	return readSpellDice(spell, level, abilities[source.ability].mod, slot ?? spell.level, bonusesOn(spellcasting, source, spell, books))?.dice;
};

test("cleric of life and wizard of evocation: more on some spells only", () => {
	const life = of("Cleric|PHB", 3, "Life|PHB");
	assert.equal(spellDice(life, "cure wounds|phb", 1), "1d8 + 6", "3 for Wisdom, and 2 + 1 for a slot of level 1");
	assert.equal(spellDice(life, "cure wounds|phb", 2), "2d8 + 7");
	assert.equal(spellDice(life, "guiding bolt|phb", 1), "4d6");
	const evoker = of("Wizard|PHB", 10, "Evocation|PHB");
	assert.equal(spellDice(evoker, "fireball|phb", 3), "8d6 + 2");
	assert.equal(spellDice(evoker, "blight|phb", 4), "8d8", "that is necromancy");
});

test("an optional feature takes the place of another one", () => {
	const names = character => sheetOf(character).features.map(it => it.name).filter(it => /Strike|Companion$/.test(it));
	const cleric = of("Cleric|PHB", 8, "Life|PHB", {}, {items: [worn("mace|phb")]});
	assert.deepEqual(names(cleric), ["Divine Strike"]);
	cleric.picks["class/Cleric|PHB/Life|PHB/optional"] = ["Blessed Strikes|8"];
	assert.deepEqual(names(cleric), ["Blessed Strikes"]);
	assert.deepEqual([feature(cleric, "Blessed Strikes").dice.dice, sheetOf(cleric).attacks[0].extras.length], ["1d8", 1]);
	const ranger = of("Ranger|XPHB", 3, "Beast Master|PHB", {"class/Ranger|XPHB/Beast Master|PHB/optional": ["Primal Companion|3"]});
	assert.deepEqual(names(ranger), ["Primal Companion"]);
});

test("draconic sorcerer: the kind of dragon decides the damage", () => {
	const base = "class/Sorcerer|PHB/Draconic|PHB";
	const character = of("Sorcerer|PHB", 6, "Draconic|PHB", {[`${base}/ancestry`]: ["fire"]});
	const sheet = sheetOf(character);
	assert.equal(sheet.ac.value, 15);
	assert.equal(sheet.hp.value, 6 + 5 * 4 + 6 * 2 + 6);
	assert.deepEqual([spellDice(character, "fire bolt|phb"), spellDice(character, "ray of frost|phb")], ["2d10 + 4", "2d8"]);
	assert.deepEqual(resists(character), []);
	use(character, "Elemental Affinity");
	assert.deepEqual(resists(character), ["fire"], "for one point");
});

test("barbarian: what rage protects from, and more with the bear", () => {
	const base = "class/Barbarian|PHB/Totem Warrior|PHB/Totem Spirit/option";
	const eagle = of("Barbarian|PHB", 3, "Totem Warrior|PHB", {[base]: ["Eagle"]});
	assert.deepEqual(resists(eagle), []);
	use(eagle, "Rage");
	assert.deepEqual(resists(eagle), ["bludgeoning", "piercing", "slashing"]);
	const bear = of("Barbarian|PHB", 3, "Totem Warrior|PHB", {[base]: ["Bear"]});
	use(bear, "Rage");
	assert.deepEqual([...new Set(resists(bear))], ["acid", "bludgeoning", "cold", "fire", "force", "lightning", "necrotic", "piercing", "poison", "radiant", "slashing", "thunder"]);
});

test("battle master: maneuvers roll the die they spend, and Relentless", () => {
	const picks = {"class/Fighter|PHB/Battle Master|PHB/Maneuvers": ["Precision Attack|PHB", "Rally|PHB", "Menacing Attack|PHB"]};
	const character = of("Fighter|PHB", 3, "Battle Master|PHB", picks);
	assert.deepEqual([left(character, "Combat Superiority"), feature(character, "Precision Attack").dice.dice, feature(character, "Rally").dice.dice], [4, "1d8", "1d8 + 4"]);
	use(character, "Precision Attack");
	assert.equal(left(character, "Combat Superiority"), 3);
	const old = of("Fighter|PHB", 15, "Battle Master|PHB", picks);
	assert.deepEqual([left(old, "Combat Superiority"), feature(old, "Menacing Attack").dice.dice], [6, "1d10"]);
	enterCombat(old, sheetOf(old));
	assert.equal(left(old, "Combat Superiority"), 6);
	empty(old, "Combat Superiority");
	assert.equal(canUse(old, sheetOf(old), feature(old, "Precision Attack")), false);
	enterCombat(old, sheetOf(old));
	assert.equal(left(old, "Combat Superiority"), 0, "it is the same combat");
	endCombat(old);
	enterCombat(old, sheetOf(old));
	assert.equal(left(old, "Combat Superiority"), 1);
});

test("once per rest, and again for points or a spell slot", () => {
	const psi = of("Fighter|PHB", 3, "Psi Warrior|TCE");
	assert.equal(left(psi, "Psionic Power"), 4);
	use(psi, "Telekinetic Movement");
	assert.equal(left(psi, "Psionic Power"), 4);
	assert.equal(isRenewing(psi, sheetOf(psi), feature(psi, "Telekinetic Movement")), true);
	use(psi, "Telekinetic Movement");
	assert.equal(left(psi, "Psionic Power"), 3);
	empty(psi, "Psionic Power");
	assert.equal(canUse(psi, sheetOf(psi), feature(psi, "Telekinetic Movement")), false);

	const drake = of("Ranger|XPHB", 3, "Drakewarden|FTD");
	use(drake, "Drake Companion");
	use(drake, "Drake Companion");
	assert.deepEqual(drake.state.slots, {1: 1});
});

test("druids: forms of stars, healing for a slot, and Wild Shape for a slot", () => {
	const stars = of("Druid|XPHB", 10, "Stars|XPHB");
	use(stars, "Archer");
	const after = left(stars, "Wild Shape");
	assert.deepEqual([after, sheetOf(stars).attacks.find(it => it.name === "Luminous arrow").dice], [2, "2d8 + 3"]);
	use(stars, "Dragon");
	assert.deepEqual([left(stars, "Wild Shape"), stars.state.on.length, sheetOf(stars).speeds.fly.value], [after, 1, 20], "from level 10 they can change without another use");
	const young = of("Druid|XPHB", 3, "Stars|XPHB");
	use(young, "Archer");
	use(young, "Dragon");
	assert.equal(left(young, "Wild Shape"), 0);

	const moon = of("Druid|XPHB", 5, "Moon|PHB");
	const healing = feature(moon, "Combat Wild Shape");
	assert.deepEqual([healing.dice.dice, healing.dice.isPerCost, healing.spends.slot], ["1d8", true, 1]);

	const wild = of("Druid|XPHB", 5, "Land|XPHB");
	empty(wild, "Wild Shape");
	assert.equal(canUse(wild, sheetOf(wild), feature(wild, "Land's Aid")), true, "Wild Resurgence gives a use for a slot");
	use(wild, "Land's Aid");
	assert.deepEqual(wild.state.slots, {1: 1});
});

test("circle of the moon: a form hits harder", async () => {
	const druid = of("Druid|XPHB", 14, "Moon|XPHB");
	const wolf = readCreature({name: "Wolf", source: "MM", size: ["M"], type: "beast", ac: [13], hp: {average: 11, formula: "2d8 + 2"}, speed: {walk: 40}, str: 12, dex: 15, con: 12, int: 3, wis: 12, cha: 6, passive: 13, cr: "1/4", action: [{name: "Bite", entries: ["{@atk mw} {@hit 4} to hit, reach 5 ft., one target. {@h}7 ({@damage 2d4 + 2}) piercing damage."]}]});
	assert.equal(sheetOf(druid).saves.con.total.value, 2);
	takeForm(druid, wolf, feature(druid, "Wild Shape").becomes);
	const sheet = sheetOf(druid);
	assert.equal(sheet.saves.con.total.value, 1 + 3, "with the constitution of the wolf");
	assert.equal(sheet.ac.value, 16);
	const [bite] = sheet.attacks;
	assert.deepEqual(bite.extras.map(id => sheet.features.find(it => it.id === id)).map(it => [it.name, it.dice.dice]), [["Lunar Form", "2d10"]]);
});

test("warlocks: the pool of Healing Light, and the kind of genie", () => {
	const celestial = of("Warlock|PHB", 10, "Celestial|XGE");
	const pool = sheetOf(celestial).resources.find(it => it.name === "Healing Light");
	assert.deepEqual([pool.max, pool.die, pool.most], [11, "1d6", 4]);
	const marid = of("Warlock|PHB", 6, "Genie|TCE", {"class/Warlock|PHB/Genie|TCE/spells/which": ["Marid"]});
	assert.deepEqual([resists(marid), feature(marid, "Genie's Wrath").dice.type, feature(marid, "Genie's Wrath").dice.dice], [["cold"], "cold", "3"]);
});

test("half of the proficiency bonus counts once, from the best of two features", () => {
	const character = make({levels: {"Fighter|PHB": 7, "Bard|PHB": 6}, scores: SCORES, picks: {"class/Fighter|PHB/subclass": ["Champion|PHB"]}});
	const {checks, skills, initiative} = sheetOf(character);
	assert.deepEqual([checks.str.value, checks.cha.value, skills.stealth.total.value, initiative.value], [3 + 3, 4 + 2, 2 + 3, 2 + 3], "3 with Remarkable Athlete, 2 with Jack of All Trades");
});

test("feats: hit points, heavy weapons, and what is in the other hand", () => {
	const at4 = (feat, more) => make({levels: {"Fighter|PHB": 4}, scores: SCORES, picks: {"class/Fighter|PHB/asi/4": [feat]}, ...more});
	assert.equal(sheetOf(at4("Tough|PHB")).hp.value - sheetOf(at4("Alert|PHB")).hp.value, 8);
	assert.equal(sheetOf(at4("Alert|PHB")).initiative.value, 7);
	const master = at4("Great Weapon Master|PHB", {items: [worn("greatsword|phb"), {...worn("rapier|phb"), slot: "ready"}]});
	const numbers = () => sheetOf(master).attacks.filter(it => it.item).map(it => [it.name, it.hit.value, it.dice]);
	const normal = numbers();
	assert.deepEqual(normal, [["Greatsword", 5, "2d6 + 3"], ["Rapier", 5, "1d8 + 3"]]);
	use(master, "Great Weapon Master");
	assert.deepEqual(numbers(), [["Greatsword", 0, "2d6 + 13"], normal[1]]);
	const wielder = at4("Dual Wielder|PHB", {items: [worn("longsword|phb"), {...worn("rapier|phb"), slot: "off"}]});
	const one = at4("Dual Wielder|PHB", {items: [worn("longsword|phb")]});
	assert.equal(sheetOf(wielder).ac.value - sheetOf(one).ac.value, 1);
});

test("war magic: safer while concentrating", () => {
	const mage = of("Wizard|PHB", 10, "War|XGE");
	const before = sheetOf(mage);
	assert.equal(before.initiative.value, 4);
	mage.state.concentration = {name: "Haste"};
	const after = sheetOf(mage);
	assert.deepEqual([after.ac.value - before.ac.value, after.saves.int.total.value - before.saves.int.total.value], [2, 2]);
	const ward = sheetOf(of("Wizard|PHB", 10, "Abjuration|PHB")).resources.find(it => it.name === "Arcane Ward");
	assert.equal(ward.max, 22);
});

test("gloom stalker: darkvision, or more of it", () => {
	const sight = race => sheetOf(of("Ranger|XPHB", 3, "Gloom Stalker|XGE", {}, {race})).grants.filter(it => it.kind === "darkvision").map(it => Number(it.name));
	assert.equal(Math.max(...sight("Human|PHB")), 60);
	assert.equal(Math.max(...sight("Tiefling|PHB")), 90);
});
