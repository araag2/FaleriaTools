import {FEATS, YOUNG_ADVENTURER} from "./aspiration.mjs";
import {ITEMS, RACES, SENSES, SUBRACES} from "./custom.mjs";
import {readJson, site} from "../../tools/tests/site.mjs";
import fs from "node:fs";

/** The site's code in Node, with the custom books and what faleria-config.json hides, and all content loaded. */
site.VetoolsConfig ??= {get: () => null};
await import("../../js/render-dice.js");
await import("../../js/utils-brew.js");
await import("../../js/faleria.js");
const {BrewDocContentMigrator} = await import("../../js/utils-brew/utils-brew-content-migrator.js");

const toBook = (json, url) => site.BrewUtil2._getBrewDoc({json, url, filename: url, isLocal: true});
const files = readJson("homebrew/index.json").toImport.map(it => `homebrew/${it}`).filter(it => fs.existsSync(it));
site.BrewUtil2._storage = {pGet: async () => null, syncGet: () => null, pSet: async () => {}, syncSet: () => {}};
site.BrewUtil2._cache_brewsLocal = [
	...files.map(url => toBook(readJson(url), url)),
	toBook({_meta: {sources: [{json: "TEST", full: "Test"}]}, charoption: [YOUNG_ADVENTURER], feat: FEATS, item: ITEMS, sense: SENSES, race: RACES, subrace: SUBRACES}, "homebrew/test.json"),
];
site.BrewUtil2._cache_brews = site.BrewUtil2._cache_brewsLocal;
site.BrewUtil2.pInit = () => BrewDocContentMigrator.pInit();

const config = readJson("faleria-config.json");
site.FaleriaUtil._disabledSources = new Set(config.disabledSources.map(it => it.toLowerCase()));
site.FaleriaUtil._disabledEntries = config.disabledEntries;
site.FaleriaUtil._isLoaded = true;
site.FaleriaUtil.pInit = async () => {};
site.ExcludeUtil._excludes = [];
site.ExcludeUtil._doBuildCache();
site.ExcludeUtil.pInitialise = async () => { site.ExcludeUtil.isInitialised = true; };

const {Books} = await import("../books.js");
/** All content, loaded. */
export const books = await new Books().pLoad("class", "subclass", "race", "background", "feat", "optionalfeature", "aspiration", "language", "condition", "sense", "spell", "item");
export {site};
