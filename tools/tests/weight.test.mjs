import assert from "node:assert/strict";
import {test} from "node:test";
import {toKg, toPounds, weightText} from "../shared/weight.js";
import {readJson, site} from "./site.mjs";

/** Weights in lb and kg, in the editor and the character app (`shared/weight.js`) and on the site (`js/faleria.js`). */

const {Parser} = site;
const asUpstream = item => Parser.itemWeightToFull(item);
const items = ["data/items.json", "data/items-base.json"].flatMap(it => Object.values(readJson(it))).filter(Array.isArray).flat().filter(it => it.weight);
const before = items.map(asUpstream);
await import("../../js/faleria.js");
const {FaleriaUtil} = site;

test("what is typed in kg comes back as the same kg", () => {
	const typed = [...Array.from({length: 99}, (_, i) => (i + 1) / 1000), ...Array.from({length: 20_000}, (_, i) => (i + 10) / 100)];
	for (const kg of typed) assert.equal(toKg(toPounds(kg)), kg);
});

test("a weight in lb that is typed as the kg it shows is still the same", () => {
	for (const lbs of [1, 1.5, 2, 3, 6, 6.5, 10, 18, 65, 100]) assert.ok(Math.abs(toPounds(toKg(lbs)) - lbs) < 0.02, `${lbs} lb.`);
	assert.equal(toKg(3), 1.36);
	assert.equal(toPounds(1.36), 3);
});

test("the site shows every item in lb or kg, never in oz", () => {
	assert.ok(before.some(it => it.includes("oz")));
	FaleriaUtil._weightUnit = "lb";
	items.forEach((item, i) => {
		const txt = Parser.itemWeightToFull(item);
		assert.match(txt, /^[\d.,]*[⅓½¼¾⅕⅛⅙]? ?lb\.( \(full\))?$/, item.name);
		if (!before[i].includes("oz")) assert.equal(txt.replace(",", ""), before[i]);
	});
	assert.equal(Parser.itemWeightToFull({weight: 0.0625}), "0.063 lb.");
	FaleriaUtil._weightUnit = "kg";
	for (const item of items) assert.equal(Parser.itemWeightToFull({weight: item.weight}).replace(",", ""), `${toKg(item.weight)} kg`);
	assert.equal(Parser.itemWeightToFull({weight: 5, weightNote: "(full)"}), "2.27 kg (full)");
	assert.equal(Parser.itemWeightToFull({}), "");
	assert.equal(Parser.itemWeightToFull({weightMult: 2}, true), "×2");
	FaleriaUtil._weightUnit = null;
});

test("the app shows lb until kg is picked", () => {
	assert.equal(weightText(6.5), "6.5 lb.");
	assert.equal(weightText(0.05), "0.05 lb.");
});
