import assert from "node:assert/strict";
import fs from "node:fs";
import {test} from "node:test";

/** Which parts of the app may use which: the rules stay free of the page, and the sheet and the encounters only share what both need. */

const importsOf = file => [...fs.readFileSync(file, "utf8").matchAll(/^import\b.*?"(\.[^"]+)";/gm)].map(it => new URL(it[1], `file:///${file}`).pathname.slice(1));
const filesIn = folder => fs.readdirSync(folder, {recursive: true}).map(it => `${folder}/${it.replaceAll("\\", "/")}`).filter(it => it.endsWith(".js"));

/** Folders, and what their files may not use. */
const BORDERS = [
	["characters/model", it => !it.startsWith("characters/model/")],
	["characters/sheet", it => it.startsWith("characters/encounter/")],
	["characters/encounter", it => it.startsWith("characters/sheet/")],
	["tools/shared", it => !it.startsWith("tools/shared/")],
];

for (const [folder, isWrong] of BORDERS) {
	if (!fs.existsSync(folder)) continue;
	test(`${folder} stays within its borders`, () => {
		const wrong = filesIn(folder).flatMap(file => importsOf(file).filter(isWrong).map(it => `${file} uses ${it}`));
		assert.deepEqual(wrong, []);
	});
}

/** Classes with which selectors of a style sheet begin. */
const classesIn = file => {
	const css = fs.readFileSync(file, "utf8").replace(/\/\*.*?\*\//gs, "");
	return new Set([...css.matchAll(/([^{}]+)\{/g)].flatMap(it => it[1].split(",")).map(it => /^\s*\.([\w-]+)/.exec(it)?.[1]).filter(Boolean));
};
/** Parts that both have: characters/style.css says how they look, and the other adds to it. */
const SHARED = ["die", "grant", "home", "hp-bar", "icon-button"];

test("the sheet and the encounters don't style each other's parts", () => {
	// Every page loads both style sheets
	const own = classesIn("characters/encounter/style.css");
	const both = [...classesIn("characters/style.css")].filter(it => own.has(it) && !it.startsWith("is-") && !SHARED.includes(it));
	assert.deepEqual(both, [], "Give the new one a name of its own");
});
