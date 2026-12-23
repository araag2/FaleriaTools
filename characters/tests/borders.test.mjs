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
