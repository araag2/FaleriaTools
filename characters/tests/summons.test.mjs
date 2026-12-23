import {abilityRows, addMember, changeCreature, creaturesIn, hurt, isSummoning, memberName, newCreature, pointsLeft, readCreature, removeMember, summon, typeOf} from "../model/summons.js";
import {castSpell, setHeroDice, spendHeroDie, takeRest} from "../model/play.js";
import {end, passRounds} from "../model/lasting.js";
import {make, sheetOf} from "./help.mjs";
import assert from "node:assert/strict";
import {books} from "./site.mjs";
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

test("hero dice", () => {
	const character = make({levels: {"Fighter|PHB": 1}});
	const {state} = character;
	assert.deepEqual(state.heroDice, {left: 0, faces: 6});
	setHeroDice(character, 1);
	setHeroDice(character, 2, 8);
	spendHeroDie(character);
	assert.deepEqual(state.heroDice, {left: 1, faces: 8});
	spendHeroDie(character);
	spendHeroDie(character);
	assert.equal(state.heroDice.left, 0);
});

test("dice with several numbers are made short", () => {
	assert.deepEqual(["1d8 + 4 + 3", "1d8", "2d6 - 1", "1d4 + 2 - 2", "3"].map(shortDice), ["1d8 + 7", "1d8", "2d6 - 1", "1d4", "3"]);
});
