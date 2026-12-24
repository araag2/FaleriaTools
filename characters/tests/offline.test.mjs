import assert from "node:assert/strict";
import {books} from "./site.mjs";
import fs from "node:fs";
import {test} from "node:test";

/** The files that the app has on the device (offline.js). After an update of the site, some may have another name. */

test("every file for offline use is there", async () => {
	const page = fs.readFileSync("characters/index.html", "utf8");
	const manifests = ["manifest", "encounters"].map(it => JSON.parse(fs.readFileSync(`characters/${it}.webmanifest`, "utf8")));
	const files = [
		...[...page.matchAll(/<(?:script|link)\b[^>]*\b(?:src|href)="([^"]+)"/g)].map(it => it[1]),
		...manifests.flatMap(({icons}) => icons).map(it => `characters/${it.src}`),
		...await books.pListLaterFiles(),
	];
	assert.ok(files.length > 30);
	assert.deepEqual(files.filter(it => !fs.existsSync(it)), []);
});

test("links to the rules of the books work: their loader needs the site's index of them", () => {
	for (const page of ["characters/index.html", "tools/editor/preview.html"]) {
		const html = fs.readFileSync(page, "utf8");
		const [index, loader] = ["omnidexer", "utils-dataloader"].map(it => html.indexOf(`src="js/${it}.js"`));
		assert.ok(index > 0 && index < loader, page);
	}
});

test("all imports are written so that the worker finds them", () => {
	const all = fs.readdirSync("characters", {recursive: true}).map(it => `characters/${it.replaceAll("\\", "/")}`).filter(it => it.endsWith(".js") && it !== "characters/offline.js");
	for (const it of all) {
		const imports = fs.readFileSync(it, "utf8").split("\n").filter(line => /^import\b/.test(line));
		assert.deepEqual(imports.filter(line => !/\b(?:from|import)\s*"\.[^"]+";/.test(line)), [], it);
	}
});
