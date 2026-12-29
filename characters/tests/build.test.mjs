import {make, pickAll, sheetOf, worn} from "./help.mjs";
import assert from "node:assert/strict";
import {books} from "./site.mjs";
import {newCharacter, readCharacter} from "../model/character.js";
import {test} from "node:test";

/** Numbers checked by hand against the books. */
const check = (sheet, expected) => assert.deepEqual({
	hp: sheet.hp.value,
	ac: sheet.ac.value,
	...("speed" in expected ? {speed: sheet.speeds.walk.value} : {}),
	...("attacks" in expected ? {attacks: sheet.attacks.map(it => `${it.name} ${it.hit.value} ${it.dice}`)} : {}),
	...("uses" in expected ? {uses: sheet.resources.map(it => `${it.name} ${it.max}/${it.per}`)} : {}),
	...("slots" in expected ? {slots: sheet.spellcasting.slots.join(), pact: sheet.spellcasting.pact ? `${sheet.spellcasting.pact.count}x${sheet.spellcasting.pact.level}` : ""} : {}),
}, expected);

test("fighter: heavy armor, shield, fighting style", () => {
	const character = make({
		scores: [15, 13, 14, 8, 12, 10],
		bonus: {str: 1, con: 2},
		levels: {"Fighter|PHB": 1},
		race: "Human|FBG",
		items: [worn("chain mail|phb"), worn("shield|phb"), worn("longsword|phb"), worn("handaxe|phb")],
		picks: {"class/Fighter|PHB/Fighting Style": ["Defense|PHB"], "class/Fighter|PHB/skills": ["skill/athletics", "skill/perception"]},
	});
	const sheet = sheetOf(character);
	check(sheet, {hp: 13, ac: 19, attacks: ["Longsword 5 1d8 + 3", "Handaxe 5 1d6 + 3", "Unarmed strike 5 4"], uses: ["Second Wind 1/short"]});
	assert.deepEqual(sheet.ac.parts, [["Chain Mail", 16], ["Shield", 2], ["Defense", 1]]);
	assert.equal(sheet.skills.athletics.total.value, 5);
	assert.equal(sheet.skills.stealth.total.value, 1);
	assert.equal(sheet.passives.perception.value, 13);
	assert.deepEqual([sheet.saves.str.total.value, sheet.saves.dex.total.value], [5, 1]);
	character.picks["class/Fighter|PHB/Fighting Style"] = ["Dueling|PHB"];
	check(sheetOf(character), {hp: 13, ac: 18, attacks: ["Longsword 5 1d8 + 5", "Handaxe 5 1d6 + 5", "Unarmed strike 5 4"]});
});

test("barbarian: without armor, and raging", () => {
	const character = make({scores: [16, 14, 16, 8, 10, 10], levels: {"Barbarian|PHB": 5}, items: [worn("greataxe|phb")]});
	check(sheetOf(character), {hp: 55, ac: 15, attacks: ["Greataxe 6 1d12 + 3", "Unarmed strike 6 4"], uses: ["Rage 3/long"]});
	character.state.on = ["class/Barbarian|PHB/Rage"];
	check(sheetOf(character), {hp: 55, ac: 15, attacks: ["Greataxe 6 1d12 + 5", "Unarmed strike 6 6"]});
	character.items.push(worn("shield|phb"));
	assert.equal(sheetOf(character).ac.value, 17);
	character.items.push(worn("plate armor|phb"));
	const inPlate = sheetOf(character);
	check(inPlate, {hp: 55, ac: 20, attacks: ["Greataxe 6 1d12 + 3", "Unarmed strike 6 4"]});
});

test("monk: martial arts and wisdom to armor class", () => {
	const items = [worn("quarterstaff|xphb"), worn("shortsword|xphb")];
	const character = make({scores: [10, 16, 14, 8, 16, 10], levels: {"Monk|XPHB": 5}, items});
	check(sheetOf(character), {hp: 38, ac: 16, attacks: ["Quarterstaff 6 1d8 + 3", "Shortsword 6 1d8 + 3", "Unarmed strike 6 1d8 + 3"]});
	character.items = [...items, worn("shield|phb")];
	check(sheetOf(character), {hp: 38, ac: 15, attacks: ["Quarterstaff 3 1d6", "Shortsword 6 1d6 + 3", "Unarmed strike 3 1"]});
});

test("paladin: magic armor and weapon, attunement, mastery", () => {
	const character = make({
		scores: [16, 10, 14, 8, 10, 16],
		levels: {"Paladin|XPHB": 3},
		items: [worn("+1 plate armor|dmg"), worn("shield|xphb"), worn("+2 longsword|dmg"), worn("ring of protection|dmg")],
		picks: {"class/Paladin|XPHB/mastery": ["longsword"]},
	});
	const sheet = sheetOf(character);
	check(sheet, {hp: 28, ac: 22, attacks: ["+2 Longsword 7 1d8 + 5", "Unarmed strike 5 4"], uses: ["Lay on Hands 15/long", "Paladin's Smite 1/long", "Channel Divinity 2/long"], slots: "3", pact: ""});
	assert.equal(sheet.attacks[0].mastery, "Sap");
	assert.equal(sheet.saves.cha.total.value, 6); // 3 + 2 + 1
	character.items.at(-1).isAttuned = false;
	assert.equal(sheetOf(character).ac.value, 21);
});

test("casters: slots, prepared and known spells", () => {
	const wizard = sheetOf(make({scores: [8, 14, 14, 18, 10, 10], levels: {"Wizard|PHB": 5}}));
	check(wizard, {hp: 32, ac: 12, slots: "4,3,2", pact: ""});
	const [{dc, attack, cantrips, prepared}] = wizard.spellcasting.sources;
	assert.deepEqual([dc.value, attack.value, cantrips, prepared], [15, 7, 4, 9]);
	assert.equal(wizard.choices.find(it => it.label === "Spellbook").count, 14);

	const warlock = sheetOf(make({scores: [8, 14, 14, 10, 10, 18], levels: {"Warlock|PHB": 11}, picks: {"class/Warlock|PHB/subclass": ["Fiend|PHB"]}}));
	check(warlock, {hp: 80, ac: 12, slots: "", pact: "3x5"});
	assert.deepEqual(warlock.choices.filter(it => it.step === "spells").map(it => [it.label, it.count]), [["Cantrips", 4], ["Spells", 11], ["Level 6 spell", 1]]);
	const options = warlock.choices.find(it => it.label === "Spells").options().map(it => it.label);
	assert.ok(options.includes("Fireball") && options.includes("Hex") && !options.includes("Magic Missile"), "the patron's spells are added to the list");
});

test("multiclassing: shared slots, hit points, proficiencies, requirements", () => {
	const character = make({scores: [10, 14, 14, 13, 10, 16], levels: {"Bard|PHB": 3, "Paladin|XPHB": 2, "Warlock|PHB": 1}});
	const sheet = sheetOf(character);
	// Caster level 3 + 1 (the 2024 paladin rounds up), and the warlock's own slot
	check(sheet, {hp: 10 + 2 * 7 + 2 * 8 + 7, ac: 12, slots: "4,3", pact: "1x1"});
	assert.equal(sheet.title, "Bard 3 / Paladin 2 / Warlock 1");
	assert.deepEqual(sheet.hitDice, {8: 4, 10: 2});
	assert.deepEqual([sheet.saves.dex.isProficient, sheet.saves.wis.isProficient], [true, false], "only the first class gives saving throws");
	assert.deepEqual(sheet.warnings.filter(it => it.step === "class").map(it => it.text), ["Multiclassing with Paladin needs Strength 13 and Charisma 13."]);

	const thirds = sheetOf(make({levels: {"Fighter|PHB": 7, "Wizard|PHB": 2}, picks: {"class/Fighter|PHB/subclass": ["Eldritch Knight|PHB"]}}));
	assert.equal(thirds.spellcasting.slots.join(), "4,3"); // 2 + 7 / 3
	const alone = sheetOf(make({levels: {"Fighter|PHB": 7}, picks: {"class/Fighter|PHB/subclass": ["Eldritch Knight|PHB"]}}));
	assert.equal(alone.spellcasting.slots.join(), "4,2");
	assert.deepEqual(alone.choices.find(it => it.label === "Cantrips").options().every(it => it.ent.level === 0), true);
});

test("hit points: rolled ones count, and constitution goes for every level", () => {
	const character = make({scores: [10, 10, 16, 10, 10, 10], levels: {"Fighter|PHB": 3}});
	character.levels[1].hp = 2;
	assert.equal(sheetOf(character).hp.value, 10 + 2 + 6 + 9);
});

test("stat increases and feats", () => {
	const character = make({scores: [17, 10, 14, 10, 10, 10], levels: {"Fighter|PHB": 8}, picks: {"class/Fighter|PHB/asi/4": ["str", "con"], "class/Fighter|PHB/asi/6": ["Resilient|PHB"]}});
	let sheet = sheetOf(character);
	const open = sheet.choices.filter(it => it.missing).map(it => `${it.at} ${it.label}`);
	assert.ok(["6 +1 to", "8 Stats or a feat", "3 Martial Archetype", "1 Fighting Style"].every(label => open.includes(label)) && !open.includes("4 Stats or a feat"), open.join());
	character.picks["class/Fighter|PHB/asi/6/Resilient|PHB/ability"] = ["wis"];
	sheet = sheetOf(character);
	assert.deepEqual(Object.values(sheet.abilities).map(it => it.score), [18, 10, 15, 10, 11, 10]);
	assert.ok(sheet.features.some(it => it.name === "Resilient"));
	character.picks["class/Fighter|PHB/asi/8"] = ["str", "str"];
	character.stats.base.str = 18;
	assert.equal(sheetOf(character).abilities.str.score, 20, "not above 20");
});

test("Faleria: the bonuses of race and background aren't used", () => {
	const scores = [10, 10, 10, 10, 10, 10];
	for (const more of [{race: "Dwarf (Forged)|FBG"}, {race: "Elf|FBG"}, {background: "Sage|XPHB"}]) {
		const sheet = sheetOf(make({scores, levels: {"Fighter|PHB": 1}, ...more}));
		assert.deepEqual(Object.values(sheet.abilities).map(it => it.score), scores);
	}
	assert.ok(!sheetOf(make({background: "Sage|XPHB"})).features.some(it => it.kind === "feat"), "nor the origin feat of a 2024 background");
});

test("Faleria: a dwarf's constitution can reach 22", () => {
	const character = make({scores: [10, 10, 19, 10, 10, 10], levels: {"Fighter|PHB": 6}, race: "Dwarf (Forged)|FBG", picks: {"class/Fighter|PHB/asi/4": ["con", "con"], "class/Fighter|PHB/asi/6": ["con", "con"]}});
	assert.equal(sheetOf(character).abilities.con.score, 22);
	character.race = "Elf|FBG";
	assert.equal(sheetOf(character).abilities.con.score, 20);
});

test("Aspiration: playable at level 0, and what is left of it later", () => {
	const character = make({scores: [10, 14, 12, 10, 10, 10], aspiration: "Young Adventurer|TEST"});
	character.items = null;
	let sheet = sheetOf(character);
	check(sheet, {hp: 6 + 1 + 1, ac: 12, attacks: ["Unarmed strike 3 1d4 + 2"]});
	assert.deepEqual([sheet.title, sheet.prof, sheet.level], ["Level 0 · Young Adventurer", 1, 0]);
	assert.deepEqual(sheet.missing, []);
	assert.deepEqual(sheet.hp.parts, [["Young Adventurer (d6)", 6], ["Constitution", 1], ["Young Blood", 1]]);
	assert.deepEqual(sheet.items.map(it => `${it.count} ${it.name}`), ["1 Common Clothes", "2 Rations (1 day)", "1 Waterskin", "1 Trinket"]);
	assert.deepEqual(sheet.coins, {gp: 5});
	assert.deepEqual(sheet.choices.map(it => [it.label, it.options().map(option => option.label).join()]), [["Skills", "Athletics,Acrobatics"], ["Saving throws", "Strength,Dexterity"]]);
	character.picks = {"aspiration/skillProficiencies": ["skill/athletics"], "aspiration/savingThrowProficiencies": ["save/dex"]};
	sheet = sheetOf(character);
	assert.deepEqual([sheet.skills.athletics.total.value, sheet.saves.dex.total.value], [1, 3]);

	character.levels = [{class: "Wizard|PHB"}];
	sheet = sheetOf(character);
	check(sheet, {hp: 7, ac: 12, attacks: ["Unarmed strike 2 1"]});
	assert.deepEqual([sheet.prof, sheet.skills.athletics.rank, sheet.saves.dex.isProficient], [2, 0, false]);
	assert.deepEqual(sheet.choices.find(it => it.id === "aspiration/feat").options().map(it => it.label), ["Athlete (Aspiration)", "Tavern Brawler (Aspiration)"]);
	character.picks["aspiration/feat"] = ["Tavern Brawler (Aspiration)|TEST"];
	sheet = sheetOf(character);
	assert.equal(sheet.attacks.at(-1).dice, "1d4");
	assert.ok(sheet.features.some(it => it.name === "From Whence You Came") && !sheet.features.some(it => it.name === "Young Blood"));
});

test("the items of the custom books are there, like the official ones", async () => {
	const {item = [], baseitem = []} = await globalThis.BrewUtil2.pGetBrewProcessed();
	const missing = [...item, ...baseitem].filter(it => !books.get("item", `${it.name}|${it.source}`));
	assert.deepEqual(missing.map(it => it.name), []);
	assert.ok(item.length);
});

test("a holy symbol of any shape can be carried, and is what a background gives", () => {
	const names = books.list("item").map(it => `${it.name}|${it.source}`);
	for (const name of ["Holy Symbol|PHB", "Arcane Focus|PHB", "Amulet|PHB"]) assert.ok(names.includes(name), name);
	assert.ok(!names.includes("Absorbing Tattoo|TCE"), "each kind of a magic item is one by itself");
	const {items, choices} = sheetOf({...make({levels: {"Cleric|PHB": 1}, background: "Acolyte|PHB"}), items: null});
	assert.equal(items.filter(it => it.ref === "Holy Symbol|PHB").length, 1);
	const options = choices.filter(it => it.kind === "item").flatMap(it => it.options()).map(it => it.label);
	assert.ok(!options.includes("Holy Symbol"), "whoever picks one picks its shape");
});

test("the conditions of the custom books are there, like the official ones", () => {
	assert.ok(books.conditions().includes("prone") && books.conditions().includes("dazed"));
	assert.equal(books.ownCondition("dazed").source, "FBG");
	assert.equal(books.ownCondition("prone"), undefined);
});

test("Aspiration: armor and weapons at level 0, and the classes it levels up to", () => {
	const base = books.get("aspiration", "Young Adventurer|TEST");
	const {aspiration} = base.foundryFlags.faleria;
	const before = {...aspiration};
	Object.assign(aspiration, {armorProficiencies: [{light: true}], weaponProficiencies: [{"longsword|phb": true}], levelsUpTo: ["Bard|PHB", "Cleric|PHB"]});
	try {
		const character = make({aspiration: "Young Adventurer|TEST"});
		const proficiencies = () => sheetOf(character).grants.filter(it => ["armor", "weapon"].includes(it.kind)).map(it => `${it.kind} ${it.name}`);
		const warnings = () => sheetOf(character).warnings.filter(it => it.step === "class").map(it => it.text);
		assert.deepEqual([proficiencies(), warnings()], [["armor light", "weapon longsword"], []]);
		character.levels = [{class: "Wizard|PHB"}];
		assert.ok(!proficiencies().includes("armor light"), "only until level 1");
		assert.deepEqual(warnings(), ["Young Adventurer levels up to Bard, Cleric."]);
		character.levels = [{class: "bard|phb"}];
		assert.deepEqual(warnings(), []);
	} finally {
		for (const key of Object.keys(aspiration)) delete aspiration[key];
		Object.assign(aspiration, before);
	}
});

test("armor says itself how much Dexterity counts", () => {
	const ac = (dex, item) => sheetOf(make({scores: [10, dex, 10, 10, 10, 10], items: [{...worn("leather armor|phb"), ...item}]})).ac.value;
	assert.deepEqual([ac(18), ac(18, {dexterityMax: null}), ac(18, {dexterityMax: 0}), ac(18, {dexterityMax: 1})], [15, 15, 11, 12]);
	assert.deepEqual([ac(6), ac(6, {dexterityMax: 0})], [9, 11], "a low Dexterity doesn't count either");
	const medium = {type: "MA", ac: 14};
	assert.deepEqual([ac(18, medium), ac(18, {...medium, dexterityMax: null}), ac(18, {...medium, dexterityMax: 0})], [16, 18, 14]);
	assert.deepEqual([ac(18, {type: "HA", ac: 16}), ac(18, {type: "HA", ac: 16, dexterityMax: 2})], [16, 18]);
});

test("level 0 without an Aspiration, and an empty character", () => {
	const sheet = sheetOf(newCharacter());
	assert.deepEqual([sheet.title, sheet.hp.value, sheet.ac.value], ["Level 0", -1, 9]);
});

test("the player's changes and own features", () => {
	const character = make({scores: [10, 10, 10, 10, 10, 10], levels: {"Fighter|PHB": 1}});
	character.changes = {"number/ac": {value: 15}, "class/Fighter|PHB/Second Wind": {name: "Breather", uses: {max: 2, per: "long"}}};
	character.own = [{id: "own/1", name: "Blessed", bonuses: [{to: "save", value: 1}, {to: "hp", value: "2 * level"}, {to: "ac", value: "nonsense"}]}];
	const sheet = sheetOf(character);
	check(sheet, {hp: 12, ac: 15, uses: ["Breather 2/long"]});
	assert.deepEqual(sheet.ac.parts, [["Base", 10], ["Set by hand", 5]]);
	assert.equal(sheet.features.find(it => it.name === "Breather").original.name, "Second Wind");
	assert.equal(sheet.saves.wis.total.value, 1);
});

test("starting equipment follows from the picks", () => {
	const character = make({levels: {"Fighter|PHB": 1},
		background: "Acolyte|PHB",
		picks: {
			"class/Fighter|PHB/equipment": ["items"],
			"class/Fighter|PHB/equipment/0": ["a"],
			"class/Fighter|PHB/equipment/1": ["b"],
			"class/Fighter|PHB/equipment/1/0": ["Longsword|PHB", "Whip|PHB"],
			"class/Fighter|PHB/equipment/2": ["b"],
			"class/Fighter|PHB/equipment/3": ["b"],
		}});
	character.items = null;
	const sheet = sheetOf(character);
	assert.deepEqual(sheet.items.filter(it => it.isWorn).map(it => it.name), ["Chain Mail", "Longsword", "Whip", "Handaxe"]);
	assert.ok(sheet.items.some(it => it.name === "Torch" && it.count === 10), "packs are unpacked");
	assert.deepEqual(sheet.coins, {gp: 15});
	character.picks["class/Fighter|PHB/equipment"] = ["gold"];
	assert.deepEqual(sheetOf(character).coins, {gp: 135});
});

test("a removed entry doesn't break a character", () => {
	const sheet = sheetOf(make({levels: {"Fighter|PHB": 1, "Gunslinger|OLD": 2}, race: "Kender|OLD", background: "Pirate|OLD", aspiration: "Hero|OLD", picks: {"class/Fighter|PHB/Fighting Style": ["Juggling|OLD"]}}));
	assert.deepEqual(sheet.missing.map(it => it.ref).sort(), ["Gunslinger|OLD", "Hero|OLD", "Juggling|OLD", "Kender|OLD", "Pirate|OLD"]);
	assert.ok(sheet.hp.value > 0);
});

test("a character keeps the features of a class that is hidden now", () => {
	const shown = new Set(books.list("class"));
	for (const cls of books.list("class", {isWithHidden: true}).filter(it => !shown.has(it) && ["PHB", "XPHB"].includes(it.source))) {
		const {features} = sheetOf(make({levels: {[`${cls.name}|${cls.source}`]: 5}}));
		assert.ok(features.length > 1, `${cls.name} (${cls.source}) has its features`);
	}
	const has = (ref, name) => books.get("class", ref).classFeatures.flat().some(it => it.name === name);
	assert.ok(has("Rogue|PHB", "Steady Aim") && has("Sorcerer|PHB", "Magical Guidance") && has("Ranger|PHB", "Favored Foe"), "and what other books add to it");
	const added = books.list("class", {isWithHidden: true}).flatMap(cls => cls.classFeatures.flat().filter(it => it.source !== cls.source));
	assert.deepEqual(added.filter(it => globalThis.FaleriaUtil.isDisabledSource(it.source)).map(it => it.name), [], "but not from a book that is switched off");
});

test("picks come back after levelling down and up again", () => {
	const character = make({levels: {"Sorcerer|PHB": 5}});
	const before = pickAll(character);
	const levels = character.levels;
	character.levels = levels.slice(0, 1);
	const low = sheetOf(character);
	assert.equal(low.choices.find(it => it.label === "Spells").picked.length, 2);
	character.levels = levels;
	assert.deepEqual(sheetOf(character).spellcasting.sources[0].spells.map(it => it.ref), before.spellcasting.sources[0].spells.map(it => it.ref));
});

test("character files", () => {
	const character = make({levels: {"Fighter|PHB": 1}});
	assert.deepEqual(readCharacter(JSON.parse(JSON.stringify(character))), character);
	const {state, ...old} = character;
	assert.deepEqual(readCharacter({...old, state: {damage: 3}}).state, {...state, damage: 3}, "what is new gets a value");
	assert.throws(() => readCharacter({name: "A list"}), /isn't a Faleria character/);
	assert.throws(() => readCharacter({...character, version: 99}), /newer version/);
});

test("a mortal type can allow another stat bonus", () => {
	const warnings = (race, bonus) => sheetOf({...make({levels: {"Fighter|PHB": 1}, race}), stats: {method: "free", base: {str: 10, dex: 10, con: 15, int: 10, wis: 10, cha: 10}, bonus}}).warnings.length;
	assert.equal(warnings("Dwarf (Ironroot)|FBG", {con: 3}), 0);
	assert.equal(warnings("Dwarf (Ironroot)|FBG", {con: 2, str: 1}), 0);
	assert.equal(warnings("Dwarf (Ironroot)|FBG", {con: 3, str: 1}), 1);
	assert.equal(warnings("Dwarf (Ironroot)|FBG", {str: 3}), 1);
	assert.equal(warnings("Dwarf (Forged)|FBG", {con: 3}), 1);
});

test("an Ironroot dwarf has one more hit point for each level, the first included", () => {
	const hp = (race, count) => sheetOf(make({levels: {"Fighter|PHB": count}, race})).hp.value;
	assert.deepEqual([1, 5].map(count => hp("Dwarf (Ironroot)|FBG", count) - hp("Dwarf (Forged)|FBG", count)), [1, 5]);
});
