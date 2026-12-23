import {addMember, changeCreature, creaturesIn, hurt, isSummoning, memberName, pointsLeft, readMounts, removeMember, setMount, summon} from "../model/summons.js";
import {abilityRows, newCreature, readCreature, typeOf} from "../model/creatures.js";
import {applyDeathSave, castSpell, setHeroDice, spendHeroDie, takeRest} from "../model/play.js";
import {canGoIn, equip} from "../model/slots.js";
import {end, passRounds} from "../model/lasting.js";
import {make, sheetOf} from "./help.mjs";
import assert from "node:assert/strict";
import {books} from "./site.mjs";
import {copyItem} from "../model/equipment.js";
import {readCharacter} from "../model/character.js";
import {shortDice} from "../model/dice.js";
import {startCombat} from "../model/round.js";
import {test} from "node:test";

// What makes creatures of a spell as strong as its level
await import("../../js/utils-ui.js");
await import("../../js/shim-esmodules.js");
const {manualFor} = await import("../books.js");
await books.pLoadCreatures();

const all = books.creatures({isWithHidden: true});
const creature = (name, source) => all.find(it => it.name === name && it.source === source);
/** A caster of level 9 with 18 Intelligence. */
const CASTER = {attack: 8, dc: 16, mod: 4, mods: {str: 0, dex: 2, con: 1, int: 4, wis: 0, cha: -1}};
const pReady = async (name, source, more = {}) => readCreature(await books.pScaleCreature(creature(name, source), {spellLevel: 3, classLevel: 9, ...more}), CASTER);
const attackOf = ({parts}, name) => { const {hit, damage, save, unit} = parts.find(it => it.name === name); return {unit, hit, damage: damage?.map(it => `${it.dice} ${it.type}`), ...save && {save: `${save.ability} ${save.dc}`}}; };

test("every spell that summons finds its creatures", () => {
	const spells = books.list("spell").filter(it => isSummoning(it));
	const shown = new Set(books.creatures());
	assert.ok(spells.length > 30, `${spells.length} spells`);
	for (const {name, source, entries} of spells) {
		const {refs, tests} = creaturesIn(entries);
		for (const ref of refs) assert.ok(books.creaturesNamed(ref).length, `${name} (${source}): ${ref}`);
		for (const fits of tests) assert.ok(all.some(it => (it.source === manualFor(source) || shown.has(it)) && fits(it)), `${name} (${source})`);
		if (!refs.length && !tests.length) assert.ok(newCreature({name, entries}).hp > 0, name);
	}
	for (const name of ["Fireball", "Haste", "Create or Destroy Water", "Conjure Barrage"]) assert.ok(!isSummoning(books.list("spell", {isWithHidden: true}).find(it => it.name === name)), name);
});

test("a link to a list of creatures is read as a test", () => {
	const {tests: [fits]} = creaturesIn(["{@filter Beasts|bestiary|challenge rating=[&0;&1/4]|type=beast|miscellaneous=!swarm}"]);
	assert.deepEqual([["Wolf", "MM"], ["Dire Wolf", "MM"], ["Goblin", "MM"], ["Swarm of Bats", "MM"]].map(it => fits(creature(...it))), [true, false, false, false]);
	assert.deepEqual(creaturesIn(["{@creature Bat} {@creature bat|MM} {@creature owl|XMM|an owl}"]).refs, ["bat|mm", "owl|xmm"]);
});

test("creatures come with the numbers of who summons them", async () => {
	const beast = await pReady("Bestial Spirit (Land)", "TCE");
	assert.deepEqual([beast.type, beast.ac, beast.hp], ["beast", 14, 35]);
	assert.deepEqual(attackOf(beast, "Maul"), {unit: "action", hit: 8, damage: ["1d8 + 7 piercing"]});
	const higher = await pReady("Bestial Spirit (Land)", "TCE", {spellLevel: 5});
	assert.deepEqual([higher.ac, higher.hp], [16, 45]);
	const defender = await pReady("Steel Defender", "TCE");
	assert.deepEqual([defender.ac, defender.hp], [15, 51]);
	assert.equal(attackOf(defender, "Force-Empowered Rend").hit, 8);
	const wolf = await pReady("Wolf", "MM");
	assert.deepEqual([wolf.ac, wolf.hp, wolf.ref], [13, 11, "Wolf|MM"]);
	assert.deepEqual(attackOf(wolf, "Bite"), {unit: "action", hit: 4, damage: ["2d4 + 2 piercing"], save: "str 11"});
	const {save, check} = abilityRows(wolf).find(it => it.id === "dex");
	assert.deepEqual([save, check], [2, 2]);
	assert.deepEqual(attackOf(await pReady("Owl", "MM"), "Talons"), {unit: "action", hit: 3, damage: ["1 slashing"]});
});

test("no creature is without the numbers that a table needs", () => {
	for (const ent of all) {
		const {name, ac, hp, abilities, parts} = readCreature(ent, CASTER);
		const label = `${name} (${ent.source})`;
		assert.ok(ac > 0 && hp > 0, `${label}: ${ac} ${hp}`);
		assert.ok(Object.values(abilities).every(Number.isInteger), label);
		for (const it of parts) assert.ok((it.hit == null || Number.isInteger(it.hit)) && (it.damage ?? []).every(({dice}) => /^[\dd +-]+$/.test(dice)) && (!it.save || it.save.dc > 0), `${label}: ${it.name} ${JSON.stringify([it.hit, it.damage, it.save])}`);
	}
	assert.equal(typeOf({type: {type: {choose: ["fey", "fiend"]}}}), null);
});

test("a creature that only its spell describes", () => {
	for (const ref of ["unseen servant|phb", "unseen servant|xphb"]) {
		const {abilities, speed} = newCreature(books.get("spell", ref));
		assert.deepEqual([abilities.str, abilities.dex, speed], [2, 10, "15 ft."], ref);
	}
	const servant = newCreature(books.get("spell", "unseen servant|phb"));
	assert.deepEqual([servant.name, servant.ac, servant.hp, servant.isOwn, servant.parts.length], ["Unseen Servant", 10, 1, false, 1]);
	assert.deepEqual([newCreature().isOwn, newCreature().parts], [true, []]);
});

test("several creatures, their hit points, and one that goes", () => {
	const character = make({levels: {"Wizard|PHB": 1}});
	startCombat(character);
	summon(character, readCreature(creature("Wolf", "MM")), {count: 2});
	const [wolves] = character.state.summons;
	const {id} = wolves;
	addMember(character, id);
	const [first, second] = wolves.members;
	assert.deepEqual(wolves.members.map(it => memberName(wolves, it)), ["Wolf 1", "Wolf 2", "Wolf 3"]);
	hurt(character, id, first.id, 4);
	hurt(character, id, second.id, 50);
	assert.deepEqual(wolves.members.map(it => pointsLeft(wolves, it)), [7, 0, 11]);
	hurt(character, id, second.id, -3);
	hurt(character, id, first.id, -50);
	assert.deepEqual(wolves.members.map(it => pointsLeft(wolves, it)), [11, 3, 11]);
	assert.deepEqual(character.state.combat.log.slice(0, 3).map(it => it.name), ["2 × Wolf appear", "Wolf 1: 4 damage taken", "Wolf 2: 50 damage taken, and it drops"]);
	removeMember(character, id, second.id);
	assert.equal(wolves.members.length, 2);
	hurt(character, id, first.id, 4);
	takeRest(character, sheetOf(character), "long");
	assert.deepEqual(wolves.members.map(it => it.damage), [0, 0]);
	end(character, id);
	assert.deepEqual([character.state.summons, character.creatures], [[], []]);
});

test("creatures go with the concentration, or when their time is over", () => {
	const character = make({levels: {"Wizard|PHB": 5}});
	const wolf = readCreature(creature("Wolf", "MM"));
	const names = () => character.state.summons.map(it => it.spell);
	const cast = ref => { const spell = books.get("spell", ref); castSpell(character, spell); summon(character, wolf, {spell: spell.name, left: 600, isMine: true}); };
	cast("conjure animals|phb");
	summon(character, wolf, {spell: "Find Familiar"});
	assert.deepEqual([names(), character.state.concentration], [["Conjure Animals", "Find Familiar"], "Conjure Animals"]);
	castSpell(character, books.get("spell", "haste|phb"));
	assert.deepEqual([names(), character.state.concentration], [["Find Familiar"], "Haste"]);
	cast("conjure animals|phb");
	end(character, character.state.summons.at(-1).id);
	assert.equal(character.state.concentration, null);
	cast("conjure animals|phb");
	assert.deepEqual(passRounds(character, 599), []);
	assert.deepEqual([passRounds(character, 1), names(), character.state.concentration], [["Wolf"], ["Find Familiar"], null]);
});

test("a creature that the player changed can come back", () => {
	const character = make({levels: {"Wizard|PHB": 1}});
	const bring = it => { summon(character, it); return character.state.summons.at(-1).id; };
	const id = bring(readCreature(creature("Wolf", "MM")));
	changeCreature(character, id, it => { it.name = "Fang"; it.hp = 20; });
	end(character, id);
	assert.deepEqual(character.creatures.map(it => [it.name, it.hp, it.members]), [["Fang", 20, []]]);
	const again = bring(character.creatures[0]);
	assert.equal(character.state.summons[0].members.length, 1);
	changeCreature(character, again, it => { it.hp = 25; });
	end(character, again);
	assert.deepEqual(character.creatures.map(it => [it.name, it.hp]), [["Fang", 25]]);
});

test("hero dice, also for a death save", () => {
	const character = make({levels: {"Fighter|PHB": 1}});
	const {state} = character;
	setHeroDice(character, 2);
	spendHeroDie(character);
	takeRest(character, sheetOf(character), "long");
	assert.equal(state.heroDice, 1);
	spendHeroDie(character);
	spendHeroDie(character);
	assert.equal(state.heroDice, 0);
	for (const [roll, total, passed, failed] of [[7, 7, 0, 1], [7, 11, 1, 0], [1, 12, 0, 2]]) {
		state.deathSaves = {passed: 0, failed: 0};
		applyDeathSave(character, sheetOf(character), roll, total);
		assert.deepEqual(state.deathSaves, {passed, failed});
	}
	assert.equal(readCharacter({...character, version: 1, state: {heroDice: {left: 3, faces: 6}}}).state.heroDice, 3);
});

/* ----- Mounts, and what creatures wear ----- */

const itemOf = (ref, more = {}) => ({...copyItem(books.get("item", ref)), ...more});
/** A character with creatures and items: `wear(name, slot, creature)` puts one on. */
function party (creatures, items) {
	const character = make({levels: {"Fighter|PHB": 5}});
	character.items = items;
	for (const [ent, opts] of creatures) summon(character, {...readCreature(ent, {...CASTER, prof: 3}), speed: `${ent.speed.walk} ft.`}, opts);
	const {summons} = character.state;
	const item = name => character.items.find(it => it.name === name);
	return {character, summons, item, wear: (name, slot = null, wearer = summons[0]) => equip(character, sheetOf(character), item(name).id, slot, wearer), gear: (at = 0) => sheetOf(character).gear[summons[at].id]};
}
const where = ({slots}) => Object.fromEntries(Object.entries(slots).map(([slot, list]) => [slot, list.map(it => it.name)]));

test("usual mounts", () => {
	const isUsual = readMounts(books.list("item", {isWithHidden: true}), books.list("spell", {isWithHidden: true}));
	assert.deepEqual([["Riding Horse", "MM"], ["Riding Horse", "FWL"], ["Warhorse", "FWL"], ["Mule", "XMM"], ["Pegasus", "MM"], ["Griffon", "MM"], ["Goblin", "MM"], ["Wolf", "MM"]].map(it => isUsual(creature(...it))), [true, true, true, true, true, true, false, false]);
});

test("a mount has its own places, and what it wears counts for it alone", () => {
	const horse = creature("Riding Horse", "MM");
	const {character, summons, wear, item, gear} = party([[horse, {isMount: true}]], [itemOf("chain mail barding|phb"), itemOf("military saddle|phb"), itemOf("bit and bridle|phb"), itemOf("rations (1 day)|phb", {count: 10}), itemOf("longsword|phb", {isWorn: true, slot: "main"})]);
	const before = sheetOf(character).load.weight;
	assert.deepEqual([gear().ac.value, gear().load], [10, {weight: 0, max: 480}]);
	for (const name of ["Chain Mail Barding", "Military Saddle", "Bit and bridle", "Rations (1 day)"]) wear(name);
	assert.deepEqual(where(gear()), {barding: ["Chain Mail Barding"], saddle: ["Military Saddle"], harness: ["Bit and bridle"], other: ["Rations (1 day)"]});
	assert.deepEqual([gear().ac.value, gear().speed.value, gear().load.weight], [16, 60, 161]);
	const sheet = sheetOf(character);
	assert.deepEqual([sheet.load.weight, sheet.items.map(it => it.name), sheet.ac.value], [before - 161, ["Longsword"], 10]);
	assert.ok(canGoIn(item("Longsword"), "other", summons[0]) && !canGoIn(item("Longsword"), "saddle", summons[0]) && !canGoIn(item("Military Saddle"), "head"));
	// Another barding takes the place of the first, which goes to the inventory
	character.items.push(itemOf("leather barding|phb"));
	wear("Leather Barding");
	assert.deepEqual([where(gear()).barding, gear().ac.value, item("Chain Mail Barding").isWorn, item("Chain Mail Barding").wearer], [["Leather Barding"], 11, false, undefined]);
	character.items.push(itemOf("horseshoes of speed|dmg"));
	wear("Horseshoes of Speed");
	assert.equal(gear().speed.value, 90);
	// It leaves: everything is the character's again, and the mount can come back
	end(character, summons[0].id);
	assert.deepEqual([character.items.filter(it => it.wearer || (it.isWorn && it.name !== "Longsword")), character.creatures.map(it => [it.name, it.isMount])], [[], [["Riding Horse", true]]]);
});

test("a companion holds and wears things too", () => {
	const {character, summons, wear, gear} = party([[creature("Steel Defender", "TCE"), {}]], [itemOf("plate armor|phb"), itemOf("shield|phb"), itemOf("+1 longsword|dmg"), itemOf("greatsword|phb"), itemOf("cloak of protection|dmg")]);
	const natural = gear().ac.value;
	for (const name of ["Plate Armor", "Shield", "+1 Longsword", "Cloak of Protection"]) wear(name);
	assert.deepEqual(where(gear()), {body: ["Plate Armor"], off: ["Shield"], main: ["+1 Longsword"], other: ["Cloak of Protection"]});
	assert.deepEqual([natural, gear().ac.value, gear().save], [15, 20, 0]);
	character.items.find(it => it.name === "Cloak of Protection").isAttuned = true;
	assert.deepEqual([gear().ac.value, gear().save, sheetOf(character).load.attuned], [21, 1, 0]);
	assert.deepEqual(gear().attacks.map(it => [it.name, it.hit, it.damage]), [["+1 Longsword", 6, [{dice: "1d8 + 3", type: "slashing"}]]]);
	wear("Greatsword", "main");
	assert.deepEqual(where(gear()), {body: ["Plate Armor"], main: ["Greatsword"], other: ["Cloak of Protection"]});
	// As a mount, it has other places
	setMount(character, summons[0].id, true);
	assert.deepEqual(where(gear()), {barding: ["Plate Armor"], other: ["Cloak of Protection", "Greatsword"]});
});

test("each mount is one of its own, and one of a spell goes with it", () => {
	const mule = creature("Mule", "MM");
	const {character, summons, wear, gear} = party([[mule, {isMount: true, count: 2}], [mule, {isMount: true}], [creature("Riding Horse", "MM"), {isMount: true, spell: "Phantom Steed", left: 600}]], [itemOf("riding saddle|phb")]);
	assert.deepEqual([summons.map(it => it.name), gear().load.max], [["Mule", "Mule 2", "Mule 3", "Riding Horse"], 420]);
	wear("Riding Saddle", null, summons[3]);
	assert.deepEqual(passRounds(character, 600), ["Riding Horse"]);
	assert.deepEqual([character.items[0].isWorn, character.creatures], [false, []]);
});

test("dice with several numbers are made short", () => {
	assert.deepEqual(["1d8 + 4 + 3", "1d8", "2d6 - 1", "1d4 + 2 - 2", "3"].map(shortDice), ["1d8 + 7", "1d8", "2d6 - 1", "1d4", "3"]);
});
