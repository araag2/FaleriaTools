import fs from "node:fs";
import process from "node:process";
import {pathToFileURL} from "node:url";

/** The site's own code in Node, reading its data from disk. Tests run from the repository's root folder. */
globalThis.FilterItem ??= class {};
const load = path => import(new URL(path, pathToFileURL(`${process.cwd()}/`)).href);
await load("js/parser.js");
await load("js/utils.js");
await load("js/render.js");
await load("js/hist.js");
await load("js/utils-dataloader.js");
const {patchLoadJson} = await load("node/util.js");
patchLoadJson();

export const site = globalThis;
export const readJson = path => JSON.parse(fs.readFileSync(path, "utf8"));
