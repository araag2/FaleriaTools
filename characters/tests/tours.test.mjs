import assert from "node:assert/strict";
import fs from "node:fs";
import {test} from "node:test";
import {TABS} from "../model/layout.js";
import {TOURS} from "../tours.js";

/** Tours point at parts of the page by name. */

const code = fs.readdirSync("characters", {recursive: true}).map(it => `${it}`).filter(it => it.endsWith(".js") && !/^(tours?\.js|tests)/.test(it)).map(it => fs.readFileSync(`characters/${it}`, "utf8")).join("\n");
/** The lines that name a part of the page for a tour. */
const named = code.split("\n").filter(it => /data-tour|\btour: |dataset\.tour/.test(it)).join("\n");
const tabs = TABS.map(it => `tab-${it.id}`);

for (const [id, steps] of Object.entries(TOURS)) {
	test(`the tour "${id}" points at what is there`, () => {
		for (const {at, title, text} of steps) {
			assert.ok(tabs.includes(at) || named.includes(`"${at}"`), `nothing on the page is called "${at}"`);
			assert.ok(title && text, `${at} says something`);
		}
		assert.equal(new Set(steps.map(it => it.at)).size, steps.length, "each part once");
	});
}
