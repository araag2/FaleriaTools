import {TABS, addCard, addTab, addToTab, cardsOf, changeCard, changeLook, changeTab, deleteCard, lookOf, moveTab, phoneOrder, placeCard, placeOnPhone, removeTab, resetTab, sendCard, setWidth, tabsOf, takeCard} from "../model/layout.js";
import {leftOf, setUsed, takeRest} from "../model/play.js";
import {make, sheetOf} from "./help.mjs";
import assert from "node:assert/strict";
import {newCharacter, readCharacter} from "../model/character.js";
import {test} from "node:test";

/** Arranging the tabs and cards of the sheet. */

const tabOf = (character, id) => tabsOf(character).find(it => it.id === id);
const ids = character => tabsOf(character).map(it => it.id);

test("without changes, the tabs are as the app has them", () => {
	const character = newCharacter();
	assert.deepEqual(ids(character), TABS.map(it => it.id));
	assert.deepEqual(tabOf(character, "main").columns, TABS[0].columns);
	assert.equal(character.layout, null);
});

test("cards move within a column, to another one, and to a new one", () => {
	const character = newCharacter();
	placeCard(character, "main", "passives", {zone: 0, at: 0});
	assert.deepEqual(tabOf(character, "main").columns[0], ["passives", "abilities", "items", "proficiencies"]);
	placeCard(character, "main", "passives", {zone: 0, at: 2});
	assert.deepEqual(tabOf(character, "main").columns[0], ["abilities", "passives", "items", "proficiencies"], "before the one that is there");
	placeCard(character, "main", "passives", {zone: 0, at: 1});
	assert.deepEqual(tabOf(character, "main").columns[0], ["abilities", "passives", "items", "proficiencies"], "on itself, nothing happens");
	setWidth(character, "main", 1, "wide");
	placeCard(character, "main", "skills", {zone: 0});
	const {columns, widths} = tabOf(character, "main");
	assert.deepEqual([columns.length, columns[0].at(-1), widths], [2, "skills", ["", "wide"]], "an empty column goes");
	placeCard(character, "main", "skills", {zone: "new"});
	assert.deepEqual(tabOf(character, "main").columns[2], ["skills"]);
	placeCard(character, "main", "attacks", {zone: "top"});
	assert.deepEqual(tabOf(character, "main").top, ["attacks"]);
	assert.deepEqual(TABS[0].columns[2], ["skills"], "the usual tabs stay as they are");
	assert.deepEqual(tabOf(character, "items").columns, TABS.find(it => it.id === "items").columns);
	resetTab(character, "main");
	assert.deepEqual(tabOf(character, "main").columns, TABS[0].columns);
});

test("cards go to another tab, away, and come back", () => {
	const character = newCharacter();
	sendCard(character, "purse", "items", "main");
	assert.deepEqual([cardsOf(tabOf(character, "main")).includes("purse"), cardsOf(tabOf(character, "items")).includes("purse")], [true, false]);
	assert.deepEqual(tabOf(character, "main").columns[2], ["skills", "purse"], "at the end of the shortest column");
	sendCard(character, "defenses", "features", "main");
	assert.equal(cardsOf(tabOf(character, "main")).filter(it => it === "defenses").length, 1, "it is there already");
	takeCard(character, "main", "skills");
	assert.equal(cardsOf(tabOf(character, "main")).includes("skills"), false);
	addToTab(character, "main", "skills");
	assert.equal(cardsOf(tabOf(character, "main")).includes("skills"), true);
});

test("a card that the app gets later shows up, one that was taken away doesn't", () => {
	const character = newCharacter();
	takeCard(character, "items", "purse");
	character.layout.tabs.items.without = ["purse"];
	character.layout.tabs.items.columns = [["equipment"], ["inventory"]];
	assert.deepEqual(tabOf(character, "items").columns, [["equipment", "companions"], ["inventory", "infusions"]]);
	character.layout.tabs.items.columns[0].push("something from a newer app");
	assert.equal(cardsOf(tabOf(character, "items")).length, 4);
});

test("a phone has an order of its own", () => {
	const character = newCharacter();
	assert.deepEqual(phoneOrder(tabOf(character, "main")).slice(0, 3), ["abilities", "attacks", "skills"]);
	placeOnPhone(character, "main", "skills", 0);
	assert.deepEqual(phoneOrder(tabOf(character, "main")).slice(0, 3), ["skills", "abilities", "attacks"]);
	assert.deepEqual(tabOf(character, "main").columns, TABS[0].columns);
	const card = addCard(character, "text");
	placeCard(character, "main", card, {zone: 1, at: 1});
	assert.deepEqual(phoneOrder(tabOf(character, "main")).slice(0, 4), ["skills", "abilities", "attacks", card], "behind the one above it");
});

test("tabs move, get names, and the player can add some", () => {
	const character = newCharacter();
	moveTab(character, "notes", "main");
	assert.equal(ids(character)[0], "notes");
	moveTab(character, "notes", "round");
	assert.deepEqual(ids(character).slice(0, 3), ["main", "round", "notes"]);
	changeTab(character, "round", {label: "Fight", isHidden: true});
	assert.deepEqual([tabOf(character, "round").label, tabOf(character, "round").isHidden, tabOf(character, "round").sign], ["Fight", true, "hourglass-half"]);
	changeTab(character, "round", {label: "", isHidden: false});
	assert.deepEqual([tabOf(character, "round").label, tabOf(character, "round").isHidden], ["Round", undefined]);
	const id = addTab(character, {label: "Ship", sign: "ship"});
	assert.equal(ids(character).at(-1), id);
	const card = addCard(character, "text");
	addToTab(character, id, card);
	assert.deepEqual(tabOf(character, id).columns, [[card], []]);
	assert.deepEqual(tabsOf(readCharacter(JSON.parse(JSON.stringify(character)))), tabsOf(character), "also from a file");
	removeTab(character, id);
	assert.equal(ids(character).includes(id), false);
	assert.equal(character.cards.length, 1);
});

test("cards have a name, icon and color, until they are deleted", () => {
	const character = newCharacter();
	const card = addCard(character, "text");
	addToTab(character, "main", card);
	changeLook(character, card, {title: "Debts", color: "red"});
	changeLook(character, card, {color: ""});
	assert.deepEqual(lookOf(character, card), {title: "Debts"});
	deleteCard(character, card);
	assert.deepEqual([lookOf(character, card), cardsOf(tabOf(character, "main")).includes(card)], [{}, false]);
});

test("counters come back with a rest, like the uses of features", () => {
	const character = make({levels: {"Fighter|PHB": 5}});
	const card = addCard(character, "counters");
	changeCard(character, card, it => it.counters.push({id: "luck", name: "Luck", max: "prof", per: "short"}, {id: "fame", name: "Fame", value: 4}));
	const find = id => sheetOf(character).resources.find(it => it.id === id);
	assert.deepEqual([find("luck").max, find("fame")], [3, undefined]);
	setUsed(character, find("luck"), 2);
	assert.equal(leftOf(character, sheetOf(character), "luck"), 1);
	takeRest(character, sheetOf(character), "short");
	assert.equal(leftOf(character, sheetOf(character), "luck"), 3);
});

test("what the player changes about a feature of the books stays next to the original", () => {
	const character = make({levels: {"Fighter|PHB": 5}});
	const {id, bonuses, entries} = sheetOf(character).features.find(it => it.name === "Second Wind");
	const ac = sheetOf(character).ac.value;
	character.changes[id] = {bonuses: [{to: "ac", value: 1}], entries: ["Catch your breath."], sign: "heart", color: "red"};
	const sheet = sheetOf(character);
	const feature = sheet.features.find(it => it.id === id);
	assert.deepEqual([sheet.ac.value - ac, feature.entries, feature.sign, feature.original.entries, feature.original.bonuses], [1, ["Catch your breath."], "heart", entries, bonuses]);
	delete character.changes[id];
	assert.equal(sheetOf(character).ac.value, ac);
});

test("a copy of a class feature goes up with the class", () => {
	const character = make({levels: {"Monk|PHB": 5}});
	const cls = sheetOf(character).classes[0].id;
	character.own.push({id: "copy", name: "Flurry (copy)", classId: cls, uses: {max: "class", per: "short"}});
	assert.equal(sheetOf(character).resources.find(it => it.id === "copy").max, 5);
});
