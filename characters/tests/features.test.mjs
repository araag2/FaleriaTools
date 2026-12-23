import {applyFeature, canUse, castSpell, getUsableSlots, leaveForm, leftOf, nextRound, setUsed, takeForm, takeRest, toggleOn} from "../model/play.js";
import {endInfusion, infuse} from "../model/infusions.js";
import {make, pickAll, sheetOf, worn} from "./help.mjs";
import {movementOf, ride, setWayToMove, startCombat} from "../model/round.js";
import {readCreature} from "../model/creatures.js";
import {summon} from "../model/summons.js";
import assert from "node:assert/strict";
import {books} from "./site.mjs";
import {canBecome} from "../model/shape.js";
import {copyItem} from "../model/equipment.js";
import {end} from "../model/lasting.js";
import {readSpellDice, bonusesOn} from "../model/spellcasting.js";
import {test} from "node:test";
import {toggleMark} from "../model/marks.js";

/** What features do in play: weapons that are special to a class, infusions, points, forms and mounts. The numbers are worked out by hand from the books. */

const of = (cls, level, subclass, picks = {}, more = {}) => {
	const base = `class/${cls}`;
	return make({levels: {[cls]: level}, ...more, picks: {...subclass && {[`${base}/subclass`]: [subclass]}, ...Object.fromEntries(Object.entries(picks).map(([key, val]) => [key.startsWith("/") ? base + key : key, val]))}});
};
/** "+6 1d8 + 3 ×2" */
const attack = (character, name) => {
	const it = sheetOf(character).attacks.find(own => own.name === name);
	return it && `${it.hit.value >= 0 ? "+" : ""}${it.hit.value} ${it.dice}${it.times > 1 ? ` ×${it.times}` : ""}`;
};
const feature = (character, name) => sheetOf(character).features.find(it => it.name === name);
const use = (character, name) => applyFeature(character, sheetOf(character), feature(character, name));

test("hexblade: Charisma for the hex weapon, and for a two-handed one only with the Pact of the Blade", () => {
	const scores = [10, 14, 14, 8, 10, 17];
	const sword = of("Warlock|PHB", 5, "Hexblade|XGE", {}, {scores, items: [worn("longsword|phb")]});
	assert.equal(attack(sword, "Longsword"), "+6 1d8 + 3");
	const great = of("Warlock|PHB", 5, "Hexblade|XGE", {}, {scores, items: [worn("greatsword|phb")]});
	assert.equal(attack(great, "Greatsword"), "+3 2d6");
	great.picks["class/Warlock|PHB/Pact Boon"] = ["Pact of the Blade|PHB"];
	great.picks["class/Warlock|PHB/Eldritch Invocations"] = ["Thirsting Blade|PHB", "Improved Pact Weapon|XGE"];
	assert.equal(attack(great, "Greatsword"), "+7 2d6 + 4 ×2");
	use(great, "Hexblade's Curse");
	assert.equal(attack(great, "Greatsword"), "+7 2d6 + 7 ×2");
	assert.equal(sheetOf(great).attacks[0].critical.from, 19);
});

test("the player picks the hex weapon, which stays on its own in the inventory", () => {
	const character = of("Warlock|PHB", 1, "Hexblade|XGE", {}, {scores: [10, 10, 10, 10, 10, 16], items: [worn("longsword|phb"), {...worn("mace|phb"), count: 2, slot: "ready"}]});
	assert.equal(attack(character, "Mace"), "+2 1d6");
	const [mark] = sheetOf(character).marks;
	toggleMark(character, sheetOf(character), mark, character.items[1].id);
	assert.deepEqual(character.items.map(it => [it.name, it.count]), [["Longsword", 1], ["Mace", 1], ["Mace", 1]]);
	assert.equal(attack(character, "Longsword"), "+2 1d8");
	assert.ok(sheetOf(character).attacks.some(it => it.name === "Mace" && it.hit.value === 5));
});

test("kensei: its weapons are monk weapons, with its features", () => {
	const base = "class/Monk|XPHB/Kensei|XGE";
	const character = of("Monk|XPHB", 6, "Kensei|XGE", {}, {scores: [10, 16, 12, 10, 14, 8], items: [worn("longsword|phb"), {...worn("longbow|phb"), slot: "ready"}]});
	assert.equal(attack(character, "Longsword"), "+0 1d8 ×2");
	const picks = sheetOf(character).choices.filter(it => /Kensei weapon/i.test(it.label));
	assert.deepEqual(picks.map(it => it.count), [1, 1, 1], base);
	const pick = (it, name) => { character.picks[it.id] = [it.options().find(option => option.label.toLowerCase() === name).value]; };
	pick(picks[0], "longsword");
	pick(picks[1], "longbow");
	assert.equal(attack(character, "Longsword"), "+6 1d8 + 3 ×2");
	assert.equal(attack(character, "Longbow"), "+6 1d8 + 3 ×2");
	const extras = name => sheetOf(character).attacks.find(it => it.name === name).extras.map(id => sheetOf(character).features.find(it => it.id === id)).map(it => `${it.name} ${it.dice.dice}`);
	assert.deepEqual(extras("Longsword"), ["Deft Strike 1d8"]);
	assert.deepEqual(extras("Longbow"), ["Kensei's Shot 1d4", "Deft Strike 1d8"]);
	assert.equal(sheetOf(character).ac.value, 15);
	startCombat(character);
	use(character, "Agile Parry");
	assert.equal(sheetOf(character).ac.value, 17);
	nextRound(character, sheetOf(character));
	assert.equal(sheetOf(character).ac.value, 15);
});

test("eldritch knight: bonded weapons, War Magic, and Action Surge", () => {
	const character = of("Fighter|PHB", 7, "Eldritch Knight|PHB", {}, {scores: [16, 10, 10, 14, 10, 10], items: [worn("greatsword|phb"), {...worn("handaxe|phb"), slot: "ready"}]});
	assert.equal(attack(character, "Greatsword"), "+6 2d6 + 3 ×2");
	assert.match(sheetOf(character).attacks[0].asBonus, /cantrip/);
	const mark = sheetOf(character).marks.find(it => it.id === "bond");
	assert.equal(mark.count, 2);
	for (const it of character.items) toggleMark(character, sheetOf(character), mark, it.id);
	assert.deepEqual(sheetOf(character).items.map(it => it.marks), [["bond"], ["bond"]]);
	startCombat(character);
	character.state.combat.spent = {action: true};
	use(character, "Action Surge");
	assert.deepEqual(character.state.combat.spent, {});
	assert.equal(canUse(character, sheetOf(character), feature(character, "Action Surge")), false);
});

test("champion and rogue: critical hits and Sneak Attack", () => {
	assert.equal(sheetOf(of("Fighter|PHB", 15, "Champion|PHB", {}, {items: [worn("greataxe|phb")]})).attacks[0].critical.from, 18);
	const barbarian = sheetOf(of("Barbarian|PHB", 13, null, {}, {items: [worn("greataxe|phb")]})).attacks[0];
	assert.deepEqual(barbarian.critical, {from: 20, dice: "2d12"});
	const rogue = sheetOf(of("Rogue|PHB", 5, null, {}, {items: [worn("rapier|phb"), {...worn("greataxe|phb"), slot: "ready"}]}));
	const sneak = rogue.features.find(it => it.name === "Sneak Attack");
	assert.equal(sneak.dice.dice, "3d6");
	assert.deepEqual(rogue.attacks.filter(it => it.item).map(it => it.extras), [[sneak.id], []]);
});

/** An artificer who knows these infusions. */
function artificer (level, subclass, names, items) {
	const character = of("Artificer|TCE", level, subclass, {}, {scores: [10, 14, 12, 18, 10, 8], items});
	const choice = sheetOf(character).choices.find(it => /infusion/i.test(it.label));
	character.picks[choice.id] = names.map(name => choice.options().find(it => it.label === name).value);
	return character;
}
const infuseIt = (character, name, item, more = {}) => infuse(character, sheetOf(character), feature(character, name), {item: character.items.find(it => it.name === item) ?? null, ...more});

test("artificer: infused items, how many there can be, and what they do", () => {
	const character = artificer(3, "Battle Smith|TCE", ["Enhanced Weapon", "Enhanced Defense", "Returning Weapon"], [worn("longsword|phb"), worn("shield|phb"), {...worn("handaxe|phb"), slot: "ready"}]);
	assert.equal(sheetOf(character).infusions.max, 2);
	assert.equal(attack(character, "Longsword"), "+2 1d8", "not magic yet, so with Strength");
	infuseIt(character, "Enhanced Weapon", "Longsword");
	assert.equal(attack(character, "Longsword"), "+7 1d8 + 5", "with Intelligence, as it is magic now");
	const before = sheetOf(character).ac.value;
	infuseIt(character, "Enhanced Defense", "Shield");
	assert.equal(sheetOf(character).ac.value, before + 1);
	const ended = infuseIt(character, "Returning Weapon", "Handaxe");
	assert.deepEqual(ended, ["Longsword"], "the oldest one ends");
	assert.equal(attack(character, "Longsword"), "+2 1d8");
	infuseIt(character, "Enhanced Defense", null, {name: "A friend's shield"});
	assert.equal(sheetOf(character).ac.value, before, "it can only be in one item");
	assert.deepEqual(character.state.infused.map(it => it.name), ["Handaxe", "A friend's shield"]);
	assert.equal(character.items.every(it => !it.bonusWeapon && !it.bonusAc), true, "the items themselves stay as they are");
});

test("artificer: attunement, charges, and magic items that are made", () => {
	const character = artificer(6, "Armorer|TCE", ["Repulsion Shield"], [worn("shield|phb")]);
	infuseIt(character, "Repulsion Shield", "Shield");
	const [shield] = sheetOf(character).items;
	assert.deepEqual([shield.isAttuned, shield.charges, shield.infusedWith], [true, 4, "Repulsion Shield"]);
	const charges = sheetOf(character).resources.find(it => it.name === "Shield");
	setUsed(character, charges, 4);
	takeRest(character, sheetOf(character), "dawn", () => 3);
	assert.equal(character.state.uses[shield.id], 1);
	endInfusion(character, character.state.infused[0].id);
	assert.equal(sheetOf(character).items[0].charges, undefined);

	const choice = sheetOf(character).choices.find(it => /infusion/i.test(it.label));
	const bag = choice.options().find(it => /Bag of Holding/.test(it.label));
	character.picks[choice.id] = [bag.value];
	const it = sheetOf(character).infusions.known[0];
	infuse(character, sheetOf(character), it, {item: copyItem(books.get("item", "bag of holding|dmg")), isNew: true});
	assert.deepEqual(sheetOf(character).items.map(own => own.name), ["Shield", "Bag of Holding"]);
	endInfusion(character, character.state.infused[0].id);
	assert.deepEqual(character.items.map(own => own.name), ["Shield"]);
});

test("armorer: the armor's weapons, and one model at a time", () => {
	const character = artificer(5, "Armorer|TCE", [], [worn("half plate armor|phb")]);
	use(character, "Guardian");
	assert.equal(attack(character, "Thunder Gauntlets"), "+7 1d8 + 4 ×2");
	use(character, "Infiltrator");
	assert.equal(attack(character, "Thunder Gauntlets"), undefined);
	assert.equal(attack(character, "Lightning Launcher"), "+7 1d6 + 4 ×2");
	assert.equal(sheetOf(character).speeds.walk.value, 35);
	takeRest(character, sheetOf(character), "long");
	assert.equal(attack(character, "Lightning Launcher"), "+7 1d6 + 4 ×2", "the model stays through a rest");
});

test("sorcerers cast with points, unless the player wants slots", () => {
	const character = of("Sorcerer|PHB", 5, null, {}, {scores: [8, 14, 14, 10, 10, 16]});
	const points = () => sheetOf(character).spellcasting.points;
	assert.deepEqual([points().max, points().name, sheetOf(character).spellcasting.slots], [32, "Sorcery points", []]);
	const usable = level => getUsableSlots(character, sheetOf(character).spellcasting, level).map(it => [it.level, it.cost, it.left]);
	assert.deepEqual(usable(1), [[1, 2, 16], [2, 3, 10], [3, 5, 6]]);
	const cast = level => castSpell(character, {name: "Spell"}, {slot: getUsableSlots(character, sheetOf(character).spellcasting, level)[0]});
	for (let i = 0; i < 6; i++) cast(3);
	assert.equal(leftOf(character, sheetOf(character), "spell-points"), 2);
	assert.deepEqual(usable(1), [[1, 2, 1]]);
	takeRest(character, sheetOf(character), "long");
	assert.equal(leftOf(character, sheetOf(character), "spell-points"), 32);
	character.picks["spellcasting/with"] = ["slots"];
	assert.equal(points(), null);
	assert.deepEqual(sheetOf(character).spellcasting.slots, [4, 3, 2]);
	assert.equal(sheetOf(character).resources.find(it => it.name === "Font of Magic").max, 5);
});

test("sorcerers of Faleria: the table of the class", () => {
	const table = [4, 8, 17, 21, 32, 38, 45, 52, 66, 74, 84, 90, 96, 101, 109, 116, 124, 132, 142, 153];
	assert.deepEqual(table.map((_, i) => sheetOf(of("Sorcerer|PHB", i + 1, null)).spellcasting.points.max), table);
	const names = sheetOf(of("Sorcerer|PHB", 5, null)).features.map(it => it.name);
	assert.deepEqual([names.includes("Magical Guidance"), names.includes("Sorcerous Versatility"), names.includes("Font of Magic")], [true, true, false]);
	const both = levels => sheetOf(make({levels})).spellcasting.points.max;
	assert.equal(both({"Sorcerer|PHB": 12, "Fighter|PHB": 3}), 90);
	assert.equal(both({"Sorcerer|PHB": 12, "Wizard|PHB": 1}), 83 + 12, "the spell points of caster level 13, and 12 for its levels");
	const adept = of("Sorcerer|PHB", 4, null, {"/asi/4": ["Metamagic Adept|TCE"]});
	assert.equal(sheetOf(adept).spellcasting.points.max, 21 + 2);
	const old = of("Sorcerer|PHB", 20, null);
	setUsed(old, sheetOf(old).spellcasting.points, 10);
	takeRest(old, sheetOf(old), "short");
	assert.equal(leftOf(old, sheetOf(old), "spell-points"), 147, "4 come back with Sorcerous Restoration");
});

test("points: spells of level 6 and higher once per long rest, metamagic from the same points, and other casters on request", () => {
	const character = of("Sorcerer|PHB", 11, null);
	const {spellcasting} = sheetOf(character);
	assert.equal(spellcasting.points.max, 73 + 11);
	const sixth = () => getUsableSlots(character, sheetOf(character).spellcasting, 6);
	castSpell(character, {name: "Spell"}, {slot: sixth()[0]});
	assert.deepEqual([leftOf(character, sheetOf(character), "spell-points"), sixth()], [75, []]);
	takeRest(character, sheetOf(character), "long");
	assert.equal(sixth().length, 1);

	const wizard = of("Wizard|PHB", 5, null);
	assert.deepEqual([sheetOf(wizard).spellcasting.points, sheetOf(wizard).spellcasting.slots], [null, [4, 3, 2]]);
	wizard.picks["spellcasting/with"] = ["points"];
	assert.deepEqual([sheetOf(wizard).spellcasting.points.max, sheetOf(wizard).spellcasting.points.name], [27, "Spell points"]);
	assert.equal(sheetOf(of("Warlock|PHB", 5, null)).choices.some(it => it.id === "spellcasting/with"), false, "pact slots stay as they are");
});

test("whatever costs points finds them, in every class and subclass", () => {
	const problems = [];
	for (const cls of books.list("class")) {
		const ref = `${cls.name}|${cls.source}`;
		for (const sub of books.subclasses(ref)) {
			const sheet = pickAll(of(ref, 20, `${sub.shortName}|${sub.source}`));
			for (const it of sheet.features) if (it.cost && !it.spends) problems.push(`${ref} ${sub.shortName}: ${it.name} needs ${it.cost.name}`);
		}
	}
	assert.deepEqual(problems, []);
});

test("features that get better don't count twice, and give back what they spend", () => {
	const bard = of("Bard|PHB", 10, null, {}, {scores: [8, 14, 12, 10, 10, 18]});
	const inspiration = sheetOf(bard).resources.filter(it => /Inspiration/.test(it.name));
	assert.deepEqual(inspiration.map(it => [it.max, it.per, it.die]), [[4, "short", "1d10"]]);
	const monk = of("Monk|XPHB", 5, null);
	use(monk, "Flurry of Blows");
	assert.equal(leftOf(monk, sheetOf(monk), feature(monk, "Flurry of Blows").spends.id), 4);
	use(monk, "Uncanny Metabolism");
	assert.equal(leftOf(monk, sheetOf(monk), feature(monk, "Flurry of Blows").spends.id), 5);
	assert.deepEqual([feature(monk, "Slow Fall").dice.dice, feature(monk, "Deflect Attacks").dice.dice], ["25", "1d10 + 5"]);
});

test("what features add to spells: Agonizing Blast on each beam, and only on that spell", () => {
	const character = of("Warlock|PHB", 5, null, {"/Eldritch Invocations": ["Agonizing Blast|PHB"]}, {scores: [8, 10, 10, 10, 10, 18]});
	const {spellcasting, level} = sheetOf(character);
	const [source] = spellcasting.sources;
	const dice = name => { const spell = books.get("spell", name); return readSpellDice(spell, level, 4, spell.level, bonusesOn(spellcasting, source, spell, books)); };
	assert.deepEqual([dice("eldritch blast|phb").dice, dice("eldritch blast|phb").times], ["1d10 + 4", 2]);
	assert.equal(dice("chill touch|phb").dice, "2d8");
});

const beast = name => ({...readCreature(books.get("monster", `${name}|xmm`) ?? books.get("monster", `${name}|mm`)), speed: "50 ft."});

test("Wild Shape: which beasts, and what stays the character's own", async () => {
	await books.pLoadCreatures(["MM", "XMM"]);
	const forms = level => feature(of("Druid|XPHB", level, null), "Wild Shape").becomes;
	assert.deepEqual([2, 4, 8].map(it => [forms(it).rating, forms(it).canFly]), [[0.25, false], [0.5, false], [1, true]]);
	const wolf = books.creatures({isWithHidden: true}).find(it => it.name === "Wolf");
	const eagle = books.creatures({isWithHidden: true}).find(it => it.name === "Giant Eagle" || it.name === "Eagle");
	assert.deepEqual([canBecome(forms(2), wolf), canBecome(forms(2), eagle), canBecome(forms(8), wolf)], [true, false, true]);

	const druid = of("Druid|XPHB", 4, null, {}, {scores: [8, 12, 14, 10, 16, 10], items: [worn("leather armor|phb"), worn("scimitar|phb")]});
	const hp = sheetOf(druid).hp.value;
	const bear = {...readCreature(wolf), name: "Bear", ac: 11, abilities: {str: 15, dex: 12, con: 18, int: 2, wis: 13, cha: 7}, speed: "40 ft., climb 30 ft.", skills: {perception: 9}};
	use(druid, "Wild Shape");
	takeForm(druid, bear, feature(druid, "Wild Shape").becomes);
	const sheet = sheetOf(druid);
	assert.deepEqual([sheet.hp.value, sheet.ac.value, sheet.speeds.walk.value, sheet.speeds.climb.value, druid.state.temp], [hp, 11, 40, 30, 4]);
	assert.deepEqual([sheet.abilities.str.score, sheet.abilities.con.score, sheet.abilities.wis.score, sheet.skills.perception.total.value], [15, 18, 16, 9]);
	assert.equal(sheet.attacks.some(it => it.name === "Scimitar"), false);
	assert.equal(druid.state.summons[0].left, 1200, "half its level in hours");
	leaveForm(druid);
	assert.equal(sheetOf(druid).ac.value, 12);

	const moon = feature(of("Druid|XPHB", 9, "Moon|XPHB", {}, {scores: [10, 10, 10, 10, 16, 10]}), "Wild Shape").becomes;
	assert.deepEqual([moon.rating, moon.temporary, moon.ac], [3, 27, 16]);
});

test("riding: the mount's speed counts, until the character gets off or the mount is gone", () => {
	const character = make({levels: {"Fighter|PHB": 1}});
	summon(character, {name: "Griffon", ac: 12, hp: 59, speed: "30 ft., fly 80 ft.", abilities: {str: 18, dex: 15, con: 16, int: 2, wis: 13, cha: 8}, saves: {}, skills: {}, parts: []}, {isMount: true});
	const [{id}] = character.state.summons;
	const moves = () => movementOf(character, sheetOf(character));
	startCombat(character);
	assert.equal(moves(), 30);
	ride(character, sheetOf(character), id);
	assert.equal(moves(), 30);
	setWayToMove(character, "fly");
	assert.equal(moves(), 80);
	end(character, id);
	assert.deepEqual([character.state.riding, moves()], [null, 30]);
});
