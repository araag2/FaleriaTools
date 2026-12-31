/**
 * FaleriaTools patch script.
 *
 * Re-applies everything FaleriaTools changes in upstream files, on top of a fresh upstream
 * (5etools-mirror-3/5etools-src) checkout. Safe to run more than once.
 *   1. RULES:  the "5etools" -> "FaleriaTools" branding (regex replacements).
 *   2. HOOKS:  small code insertions that call into our own `js/faleria.js`
 *              (site-wide disabled sources, the "Faleria" source filter group, weights in lb or kg,
 *              a page for Aspirations...).
 *
 * Usage (from repo root):  node node/faleria-patch.js
 *
 * Every rule/hook reports what it did. On a fresh upstream checkout, a rule reporting 0, or a hook
 * reporting a missing anchor, means upstream changed that code: update the rule/hook by hand.
 *
 * Deliberately NOT touched (functional identifiers, not branding):
 *   - `{@5etools ...}` / `{@5etoolsImg ...}` / `{@5etoolsAudio ...}` render tags
 *   - `<!--5ETOOLS_*-->` build markers, `5ETOOLS_VERSION__OPEN/CLOSE`
 *   - `5etools.*` extension message types, `5etools-utils` npm package imports
 *   - ad slot IDs, `static.5etools.com`, `5etools-img` / `5etools-mirror-*` URLs
 *   - anything under `data/`
 */

import fs from "fs";
import path from "path";
import {execSync} from "child_process";

const NAME = "FaleriaTools";
const NAME_SPACED = "Faleria Tools";
const DESCRIPTION = "A suite of tools for the Adventurers of Faleria to use.";

const EXTS = new Set([".html", ".hbs", ".js", ".mjs", ".xml", ".webmanifest", ".md"]);
const EXCLUDE_DIRS = ["data/", "search/", "lib/", "test/", "homebrew/", "prerelease/", "node_modules/", "spellcheck/"];
const EXCLUDE_FILES = new Set(["node/faleria-patch.js", "js/faleria.js", "CLAUDE.md"]);

const isPage = f => f.endsWith(".html") || f.endsWith(".hbs");

/** @type {Array<{name: string, files?: (f: string) => boolean, find: RegExp, replace: string | Function}>} */
const RULES = [
	// region Generic: titles, meta tags, descriptions
	{name: "title suffix '- 5etools'", find: /(?<=- )5etools\b(?![-.\w])/g, replace: NAME},
	{name: "hist.js bare title", find: /""\}5etools`/g, replace: `""}${NAME}\``},
	{name: "<title>5etools</title>", find: /<title>5etools<\/title>/g, replace: `<title>${NAME}</title>`},
	{name: "hbs title fallback", find: /\{\{else\}\}5etools\{\{\/if\}\}/g, replace: `{{else}}${NAME}{{/if}}`},
	{name: "meta content=\"5etools\"", find: /content="5etools"/g, replace: `content="${NAME}"`},
	{name: "'Search 5etools'", find: /Search 5etools\b/g, replace: `Search ${NAME}`},
	{name: "site description", find: /A suite of (?:browser-based )?tools for 5th Edition\s+Dungeons &(?:amp;)? Dragons players and Dungeon Masters\./g, replace: DESCRIPTION},
	{name: "open-search description prefix", files: f => f === "open-search.xml", find: /<Description>5etools:/g, replace: `<Description>${NAME}:`},
	{name: "manifest name/short_name", files: f => f === "manifest.webmanifest", find: /"(name|short_name)": "5etools"/g, replace: `"$1": "${NAME}"`},
	{name: "navbar title", find: /5e<span>tools<\/span>/g, replace: "Faleria <span>Tools</span>"},
	// endregion

	// region Redirect page generator (5etools.html -> faleriatools.html)
	{name: "redirect generator class", files: f => f.startsWith("node/"), find: /_PageGenerator5etools\b/g, replace: "_PageGeneratorFaleriaTools"},
	{name: "redirect generator page", files: f => f.startsWith("node/"), find: /_page = "5etools\.html";/g, replace: `_page = "faleriatools.html";`},
	// endregion

	// region Index / Plutonium page prose (templates + generated HTML)
	{name: "Discord alert comment", files: isPage, find: /[ \t]*<!--\s*<div class="alert alert-warning">-->\r?\n[ \t]*<!--[^\n]*Discord update[^\n]*-->\r?\n[ \t]*<!--\s*<\/div>-->\r?\n/g, replace: ""},
	{name: "'Use Discord?' section", files: isPage, find: /<h3>Use Discord\?<\/h3>\s*<p>Join the <a href="https:\/\/discord\.gg\/5etools"[^\n]*<\/p>\s*(?=<h3>)/g, replace: ""},
	{name: "'5etools platform/integration'", files: f => isPage(f) || f.startsWith("node/"), find: /the 5etools (platform|integration)\b/g, replace: `the ${NAME} $1`},
	{name: "'5etools' content'", files: isPage, find: /of 5etools' content/g, replace: `of ${NAME}' content`},
	{name: "FAQ: Is it free?", files: isPage, find: /<p><b>Is it free\?<\/b>[^\n]*<\/p>/g, replace: `<p><b>Is it free?</b> Yes. See the <code>README</code> for local setup and usage guidance.</p>`},
	{name: "FAQ: Can I contribute?", files: isPage, find: /<p><b>Can I contribute\?<\/b>[^\n]*<\/p>/g, replace: `<p><b>Can I contribute?</b> Absolutely. Check <a href="CONTRIBUTING.md" rel="noopener noreferrer">CONTRIBUTING.md</a> for contribution guidelines.</p>`},
	{name: "FAQ: Other versions?", files: isPage, find: /<p><b>Other versions\?<\/b>[^\n]*<\/p>/g, replace: `<p><b>Other versions?</b> Refer to your fork release/tag history for archived versions.</p>`},
	{name: "Self-hosting: name", files: isPage, find: /host a copy of 5etools on/g, replace: `host a copy of ${NAME_SPACED} on`},
	{name: "Self-hosting: download links", files: isPage, find: /<a href="https:\/\/github\.com\/5etools-mirror-3\/5etools-src\/releases\/latest"[^>]*>Download the files<\/a>.*?and enjoy!/g, replace: "Download this fork's files and copy them into your server's root directory."},
	{name: "Disclaimer", files: isPage, find: />5etools is intended/g, replace: `>${NAME} is intended`},
	{name: "Footer copyright", files: isPage, find: /(<span id="current_year">\d+<\/span>) 5etools\b/g, replace: `$1 ${NAME}`},
	{name: "Footer trademark", files: isPage, find: /<i>5etools&reg;/g, replace: `<i>${NAME}&reg;`},
	{name: "Plutonium prose", files: isPage, find: /\b(found in|provided by|have|from) 5etools(?=[ ,])/g, replace: `$1 ${NAME}`},
	// endregion

	// region JS
	{name: "browsercheck", files: f => f === "js/browsercheck.js", find: /\b5etools recommends/g, replace: `${NAME_SPACED} recommends`},
	{name: "dmscreen Discord link", files: f => f === "js/dmscreen.js", find: /drop past our <a href="https:\/\/discord\.gg\/5etools"[^>]*>Discord<\/a>\./g, replace: "please open an issue in this fork's repository."},
	{name: "brew manager Discord link", files: f => f.startsWith("js/utils-brew/"), find: /, or stop by our <a href="https:\/\/discord\.gg\/5etools"[^>]*>Discord<\/a>/g, replace: ""},
	{name: "index.js version link", files: f => f === "js/index.js", find: /(#version_number`\)[^\n]*?attr\("href", )`https:\/\/github\.com\/5etools-mirror-3\/5etools(?:-2014)?-src\/releases\/latest`/g, replace: "$1`./`"},
	{name: "changelog release URL", files: f => f === "js/utils-changelog.js", find: /_RELEASE_URL = "https:\/\/github\.com\/5etools-mirror-3\/5etools(?:-2014)?-src\/releases"/g, replace: `_RELEASE_URL = "./"`},
	{name: "config @tag help", files: f => f.startsWith("js/utils-config/"), find: /rendering a 5etools "@tag"/g, replace: `rendering a ${NAME_SPACED} "@tag"`},
	{name: "source builder 'Converted By'", files: f => f.startsWith("js/utils-ui/"), find: /to 5etools' format/g, replace: `to ${NAME_SPACED} format`},
	{name: "settings export file name", files: f => f === "js/navigation.js", find: /userDownload\("5etools", dump, \{fileType: "5etools"\}\)/g, replace: `userDownload("faleria-tools", dump, {fileType: "faleria-tools"})`},
	{name: "settings import file types", files: f => f === "js/navigation.js", find: /expectedFileTypes: \["5etools"\]/g, replace: `expectedFileTypes: ["faleria-tools", "5etools"]`},
	// endregion

	// region Faleria terminology: "Races" are shown as "Mortal Types" (labels only; URLs, data and filters keep "race")
	{name: "Mortal Types: page title", files: f => f === "node/generate-pages/generate-pages-page-generator-config-list.js", find: /(_page = UrlUtil\.PG_RACES;\r?\n\t_pageTitle = )"(?:Races|Species)";/g, replace: `$1"Mortal Types";`},
	{name: "Mortal Types: nav menu", files: f => f === "js/navigation.js", find: /page: "races\.html", aText: "(?:Races|Species)"/g, replace: `page: "races.html", aText: "Mortal Types"`},
	{name: "Mortal Types: home page tile", files: f => f === "node/generate-pages/template/page/template-page-index.hbs", find: /home__lbl-page">(?:Races|Species)</g, replace: `home__lbl-page">Mortal Types<`},
	{name: "Mortal Types: page name", files: f => f === "js/utils.js", find: /UrlUtil\.PG_TO_NAME\[UrlUtil\.PG_RACES\] = "(?:Races|Species)";/g, replace: `UrlUtil.PG_TO_NAME[UrlUtil.PG_RACES] = "Mortal Types";`},
	{name: "Mortal Types: search category", files: f => f === "js/parser.js", find: /Parser\.CAT_ID_TO_FULL\[Parser\.CAT_ID_RACE\] = "(?:Race|Species)";/g, replace: `Parser.CAT_ID_TO_FULL[Parser.CAT_ID_RACE] = "Mortal Type";`},
	// endregion

	// region Markdown
	{name: "README title", files: f => f === "README.md", find: /^# 5e\.tools$/m, replace: `# ${NAME_SPACED}`},
	{name: "README site + Discord links", files: f => f === "README.md", find: /Visit the \[main site\][^\n]*\r?\n\r?\n\[Join the 5etools Discord here!\][^\n]*/g, replace: "Visit your fork deployment (for example, `index.html`) to use the site."},
	{name: "CONTRIBUTING typos", files: f => f === "CONTRIBUTING.md", find: /Small fixes and tweaks, especially typos, should be reported via[^\n]*/g, replace: "Small fixes and tweaks, especially typos, should be reported as GitHub issues in this fork."},
	{name: "CONTRIBUTING features", files: f => f === "CONTRIBUTING.md", find: /All feature requests should be done via[^\n]*/g, replace: "Feature requests should be opened as GitHub issues in this fork."},
	{name: "CONTRIBUTING code", files: f => f === "CONTRIBUTING.md", find: /Should you wish to directly contribute code towards a new feature, preferably get in touch via[^\n]*/g, replace: "Should you wish to directly contribute code towards a new feature, open an issue first to discuss scope and approach. If the feature is deemed acceptable and sufficiently distinct, open a pull request."},
	{name: "CONTRIBUTING bugs", files: f => f === "CONTRIBUTING.md", find: /Bugs should be reported via the `\/bugreport`[^\n]*/g, replace: "Bugs should be reported as GitHub issues in this fork."},
	{name: "NOTES_FAVICON prose", files: f => f === "NOTES_FAVICON.md", find: /\b5etools\b/g, replace: NAME_SPACED},
	// endregion
];

/**
 * Code hooks into upstream files. Each inserts `text` before/after a unique `anchor` (or replaces it, with `replace`).
 * A hook is skipped in a file that already contains its `text`, so re-runs are no-ops.
 * `files`: exact paths (each one must contain the anchor), or a predicate (applied where the anchor is found).
 * @type {Array<{name: string, files: string[] | ((f: string) => boolean), anchor: string, text: string, position: "before" | "after" | "replace"}>}
 */
const HOOKS = [
	// region `js/faleria.js` on every page (right after `js/utils.js`)
	{
		name: "load js/faleria.js",
		files: f => isPage(f),
		anchor: `<script type="text/javascript" defer src="js/utils.js"></script>\n`,
		position: "after",
		text: `<script type="text/javascript" defer src="js/faleria.js"></script>\n`,
	},
	// endregion

	// region The character app (`characters/`), first in the Player menu, and its encounter tracker, first in that of the DM
	{
		name: "Nav menu: Character Creator & Sheet",
		files: ["js/navigation.js"],
		anchor: `		this._addElement_dropdown({category: NavBar._CAT_PLAYER});\n`,
		position: "after",
		text: `		this._addElement_li({keyPath: [NavBar._CAT_PLAYER], page: "characters/", aText: "Character Creator & Sheet"}); // FaleriaTools\n		this._addElement_divider({keyPath: [NavBar._CAT_PLAYER]}); // FaleriaTools\n`,
	},
	{
		name: "Nav menu: Encounter Tracker",
		files: ["js/navigation.js"],
		anchor: `		this._addElement_dropdown({category: NavBar._CAT_DUNGEON_MASTER});\n`,
		position: "after",
		text: `		this._addElement_li({keyPath: [NavBar._CAT_DUNGEON_MASTER], page: "characters/", aHash: "encounters", aText: "Encounter Tracker"}); // FaleriaTools\n`,
	},
	// endregion

	// region Aspirations: a page of their own (`js/aspirations.js`), next to the classes
	{
		name: "Aspirations: nav menu, below Classes",
		files: ["js/navigation.js"],
		anchor: `		this._addElement_li({keyPath: [NavBar._CAT_PLAYER], page: "classes.html", aText: "Classes"});\n`,
		position: "after",
		text: `		this._addElement_li({keyPath: [NavBar._CAT_PLAYER], page: "aspirations.html", aText: "Classes - Aspirations"}); // FaleriaTools\n`,
	},
	{
		name: "Aspirations: generate the page (import)",
		files: ["node/generate-pages/generate-pages-page-generator-config.js"],
		anchor: `import {PAGE_GENERATORS_SEO_INDEX} from "./generate-pages-page-generator-config-seo.js";\n`,
		position: "after",
		text: `import {PAGE_GENERATORS_FALERIA} from "./generate-pages-page-generator-config-faleria.js"; // FaleriaTools\n`,
	},
	{
		name: "Aspirations: generate the page",
		files: ["node/generate-pages/generate-pages-page-generator-config.js"],
		anchor: `\t...PAGE_GENERATORS_SEO_INDEX,\n`,
		position: "after",
		text: `\t...PAGE_GENERATORS_FALERIA, // FaleriaTools\n`,
	},
	{
		name: "Aspirations: not among the other character creation options",
		files: ["js/charcreationoptions.js"],
		anchor: `\tgetListItem (it, itI, isExcluded, hash) {\n`,
		position: "before",
		text: `\t// FaleriaTools
	async _pOnLoad_pGetData () {
		const data = await super._pOnLoad_pGetData();
		return globalThis.FaleriaUtil?.withoutAspirations(data) ?? data;
	}

`,
	},
	{
		name: "Aspirations: loaded as character creation options",
		files: ["js/utils-dataloader/utils-dataloader-internal-util.js"],
		anchor: `\tstatic getCleanPage ({page}) { return page.toLowerCase(); }\n`,
		position: "replace",
		text: `\tstatic getCleanPage ({page}) { return page.toLowerCase().replace("aspirations.html", "charcreationoptions.html"); } // FaleriaTools\n`,
	},
	{
		name: "Aspirations: shown as character creation options",
		files: ["js/render.js"],
		anchor: `\t\t\tcase UrlUtil.PG_CHAR_CREATION_OPTIONS: return Renderer.charoption.getCompactRenderedString.bind(Renderer.charoption);\n`,
		position: "before",
		text: `\t\t\tcase "aspirations.html": // FaleriaTools\n`,
	},
	{
		name: "Aspirations: not under the other options in the search",
		files: ["js/omnidexer.js"],
		anchor: `\t\t\tbaseUrl: "charcreationoptions.html",\n`,
		position: "after",
		text: `\t\t\tfilter: it => globalThis.FaleriaUtil?.isAspiration(it), // FaleriaTools\n`,
	},
	{
		name: "Aspirations: a category of their own in the search",
		files: ["js/omnidexer.js"],
		anchor: `\tnew IndexableFileCharCreationOptions(),\n`,
		position: "after",
		text: `\t...globalThis.FaleriaUtil?.getIndexables(IndexableFile) ?? [], // FaleriaTools\n`,
	},
	// endregion

	// region Armor: a `dexterityMax` of 0 is armor that Dexterity adds nothing to, also when it is light or medium
	{
		name: "Armor: no \"+ Dex\" with a maximum of 0",
		files: ["js/render.js"],
		anchor: `const isAddDex = item.dexterityMax !== undefined || ![`,
		position: "replace",
		text: `const isAddDex = item.dexterityMax !== undefined ? item.dexterityMax !== 0 : ![/* FaleriaTools */`,
	},
	// endregion

	// region Items and races: what our editor adds to them
	{
		name: "Weapons: several types of damage",
		files: ["js/render.js"],
		anchor: `\t\t\t\t\titem.dmgType ? Parser.dmgTypeToFull(item.dmgType) : "",\n`,
		position: "replace",
		text: `\t\t\t\t\tglobalThis.FaleriaUtil?.getDamageTypesText(item) ?? (item.dmgType ? Parser.dmgTypeToFull(item.dmgType) : ""), // FaleriaTools\n`,
	},
	{
		name: "Weapons: several types of damage in the filter",
		files: ["js/filter-items.js"],
		anchor: `this._damageTypeFilter.addItem(item.dmgType);`,
		position: "replace",
		text: `this._damageTypeFilter.addItem(globalThis.FaleriaUtil?.getDamageTypes(item) ?? item.dmgType); // FaleriaTools`,
	},
	{
		name: "Weapons: filtered by any of their types of damage (equipment)",
		files: ["js/filter-items.js"],
		anchor: `\t\t\tit._fProperties,\n\t\t\tit._category,\n\t\t\tit._fCost,\n\t\t\tit.weight,\n\t\t\tit._fFocus,\n\t\t\tit.dmgType,\n`,
		position: "replace",
		text: `\t\t\tit._fProperties,\n\t\t\tit._category,\n\t\t\tit._fCost,\n\t\t\tit.weight,\n\t\t\tit._fFocus,\n\t\t\tglobalThis.FaleriaUtil?.getDamageTypes(it) ?? it.dmgType, // FaleriaTools\n`,
	},
	{
		name: "Weapons: filtered by any of their types of damage (items)",
		files: ["js/filter-items.js"],
		anchor: `\t\t\tit._fAttunement,\n\t\t\tit._category,\n\t\t\tit._fCost,\n\t\t\tit.weight,\n\t\t\tit._fFocus,\n\t\t\tit.dmgType,\n`,
		position: "replace",
		text: `\t\t\tit._fAttunement,\n\t\t\tit._category,\n\t\t\tit._fCost,\n\t\t\tit.weight,\n\t\t\tit._fFocus,\n\t\t\tglobalThis.FaleriaUtil?.getDamageTypes(it) ?? it.dmgType, // FaleriaTools\n`,
	},
	{
		name: "Weapons: ammunition",
		files: ["js/render.js"],
		anchor: `\t\tconst ptProperties = Renderer.item._getPropertiesText(item, {renderer});\n`,
		position: "replace",
		text: `\t\tconst ptProperties = globalThis.FaleriaUtil?.withAmmunition(Renderer.item._getPropertiesText(item, {renderer}), item, renderer) ?? Renderer.item._getPropertiesText(item, {renderer}); // FaleriaTools\n`,
	},
	{
		name: "Armor and tools: categories",
		files: ["js/render.js"],
		anchor: `entrySubType: item._entrySubType} = Renderer.item.getRenderableTypeEntriesMeta(item, {styleHint}));\n`,
		position: "after",
		text: `\t\tglobalThis.FaleriaUtil?.addItemCategory(item); // FaleriaTools\n`,
	},
	{
		name: "Races: a larger bonus instead of the usual ones",
		files: ["js/render.js"],
		anchor: `entry: Renderer.getAbilityData(ent.ability).asText} : null),`,
		position: "replace",
		text: `entry: \`\${Renderer.getAbilityData(ent.ability).asText}\${globalThis.FaleriaUtil?.getStatBonusText(ent) ?? ""}\`} : null), // FaleriaTools`,
	},
	{
		name: "Races: subraces with ability scores of their own",
		files: ["js/render.js"],
		anchor: `\t\t// merge names, abilities, entries, tags\n\t\tif (cpySr.name) {\n`,
		position: "before",
		text: `\t\tglobalThis.FaleriaUtil?.prepareSubrace(cpy, cpySr); // FaleriaTools\n`,
	},
	// endregion

	// region Distances in feet, in meters, or both
	{
		name: "Distances: switch in the menu",
		files: ["js/navigation.js"],
		anchor: `\t\tthis._addElement_li({page: "https://wiki.tercept.net/en/5eTools", aText: "Help", isExternal: true});\n`,
		position: "after",
		text: `\t\tglobalThis.FaleriaUtil?.addDistanceSwitch(this._tree.getNode({keyPath: null}).getBodyElement()); // FaleriaTools\n`,
	},
	// endregion

	// region Conditions
	{
		name: "Conditions: links to those of the custom books",
		files: ["js/parser.js"],
		anchor: `\`{@condition \${str}}\``,
		position: "replace",
		text: `\`{@condition \${globalThis.FaleriaUtil?.getConditionUid(str) ?? str}}\`/* FaleriaTools */`,
	},
	// endregion

	// region Weights in lb or kg, as picked on the device, instead of lb and oz
	{
		name: "Weights: text in the picked unit",
		files: ["js/parser.js"],
		anchor: `Parser.itemWeightToFull = function (item, isShortForm) {\n`,
		position: "after",
		text: `\tif (item.weight && globalThis.FaleriaUtil) return globalThis.FaleriaUtil.getWeightText(item); // FaleriaTools\n`,
	},
	{
		name: "Weights: stat block, click to switch",
		files: ["js/render-items.js"],
		anchor: `, Parser.itemWeightToFull(ent)]`,
		position: "replace",
		text: `, globalThis.FaleriaUtil?.getWeightHtml(ent) || Parser.itemWeightToFull(ent) /* FaleriaTools */]`,
	},
	{
		name: "Weights: compact stat block, click to switch",
		files: ["js/render.js"],
		anchor: `, Parser.itemWeightToFull(item)]`,
		position: "replace",
		text: `, globalThis.FaleriaUtil?.getWeightHtml(item) || Parser.itemWeightToFull(item) /* FaleriaTools */]`,
	},
	{
		name: "Weights: what a mount can carry",
		files: ["js/render.js"],
		anchor: `damageParts.push(\`Carrying Capacity: \${item.carryingCapacity} lb.\`);`,
		position: "replace",
		text: `damageParts.push(\`Carrying Capacity: \${globalThis.FaleriaUtil?.getWeightHtml({weight: item.carryingCapacity}) || \`\${item.carryingCapacity} lb.\`}\`); // FaleriaTools`,
	},
	{
		name: "Weights: filter",
		files: ["js/filter-common.js"],
		anchor: `\t\t\tdisplayFn: it => \`\${it} lb.\`,\n`,
		position: "replace",
		text: `\t\t\tdisplayFn: it => globalThis.FaleriaUtil?.getWeightText({weight: it}) ?? \`\${it} lb.\`, // FaleriaTools\n`,
	},
	{
		name: "Weights: labels of the filter follow the unit",
		files: ["js/filter-items.js"],
		anchor: `\t\tthis._weightFilter = FilterCommon.getWeightFilter({maxLbs: 100});\n`,
		position: "after",
		text: `\t\tglobalThis.FaleriaUtil?.setWeightFilter(this._weightFilter); // FaleriaTools\n`,
	},
	{
		name: "Weights: list of mundane items",
		files: ["js/items/items-listrow.js"],
		anchor: `\t\teleWeight.textContent = item._l_weight;\n\n`,
		position: "replace",
		text: `\t\teleWeight.textContent = item._l_weight;\n\t\tglobalThis.FaleriaUtil?.showWeight(eleWeight, item); // FaleriaTools\n\n`,
	},
	{
		name: "Weights: list of magic items",
		files: ["js/items/items-listrow.js"],
		anchor: `\t\teleWeight.textContent = item._l_weight;\n\t\teleAttunement`,
		position: "replace",
		text: `\t\teleWeight.textContent = item._l_weight;\n\t\tglobalThis.FaleriaUtil?.showWeight(eleWeight, item); // FaleriaTools\n\t\teleAttunement`,
	},
	{
		name: "Weights: pinned items",
		files: ["js/items.js"],
		anchor: `\t\tconst listItem = new ListItem({\n\t\t\tid: hash,\n`,
		position: "before",
		text: `\t\tglobalThis.FaleriaUtil?.showWeight(ele.querySelector("a").children[1], item); // FaleriaTools\n`,
	},
	{
		name: "Weights: total of the pinned items",
		files: ["js/items.js"],
		anchor: `\t\tthis._totalWeight.vee.txt(Parser.itemWeightToFull({weight}, true));\n`,
		position: "after",
		text: `\t\tglobalThis.FaleriaUtil?.showWeight(this._totalWeight, {weight}); // FaleriaTools\n`,
	},
	{
		name: "Weights: lb/kg buttons on the items page",
		files: ["js/items.js"],
		anchor: `\t_pOnLoad_initVisibleItemsDisplay () {\n`,
		position: "after",
		text: `\t\tglobalThis.FaleriaUtil?.addWeightSwitches(); // FaleriaTools\n`,
	},
	// endregion

	// region Official images: `img/` is not in the repo, so load them from upstream's image repo (as `.github/set-img-root.sh` does)
	{
		name: "Images: DEPLOYED_IMG_ROOT = 5etools-img",
		files: ["js/utils.js"],
		anchor: `globalThis.DEPLOYED_IMG_ROOT = undefined;`,
		position: "replace",
		text: `globalThis.DEPLOYED_IMG_ROOT = "https://raw.githubusercontent.com/5etools-mirror-3/5etools-img/main/"; // FaleriaTools`,
	},
	{
		name: "Images: bestiary stat block texture",
		files: ["css/bestiary.css", "scss/bestiary.scss"],
		anchor: `url("../img/bestiary/stat-block-top-texture.webp")`,
		position: "replace",
		text: `url("https://raw.githubusercontent.com/5etools-mirror-3/5etools-img/main/bestiary/stat-block-top-texture.webp")`,
	},
	// endregion

	// region Site-wide disabled sources (`ExcludeUtil`, js/utils.js)
	{
		name: "ExcludeUtil: load config before building blocklist",
		files: ["js/utils.js"],
		anchor: `\t\tExcludeUtil.pSave = MiscUtil.throttle(ExcludeUtil._pSave, 50);\n`,
		position: "after",
		text: `\t\tawait globalThis.FaleriaUtil?.pInit(); // FaleriaTools\n`,
	},
	{
		name: "ExcludeUtil: add disabled sources to blocklist cache",
		files: ["js/utils.js"],
		anchor: `\t\tExcludeUtil._excludes
			.forEach(({source, category, hash}) => {
				const [cacheUid] = ExcludeUtil._getCacheUids(hash, category, source, {isExact: true});
				ExcludeUtil._cache_excludesLookup[cacheUid] = true;
			});\n`,
		position: "after",
		text: `\t\t// FaleriaTools: site-wide disabled sources (from \`faleria-config.json\`)
		(globalThis.FaleriaUtil?.getSiteExcludes() || [])
			.forEach(({source, category, hash}) => {
				const [cacheUid] = ExcludeUtil._getCacheUids(hash, category, source, {isExact: true});
				ExcludeUtil._cache_excludesLookup[cacheUid] = true;
			});\n`,
	},
	{
		name: "ExcludeUtil: don't skip checks when only site excludes exist",
		files: ["js/utils.js"],
		anchor: `\t\tif (!ExcludeUtil._excludes || !ExcludeUtil._excludes.length) return false;\n`,
		position: "replace",
		text: `\t\tif (!ExcludeUtil._excludes || (!ExcludeUtil._excludes.length && !globalThis.FaleriaUtil?.getSiteExcludes().length)) return false; // FaleriaTools\n`,
	},
	{
		name: "ExcludeUtil: isAnyExcludes counts site excludes",
		files: ["js/utils.js"],
		anchor: `\tstatic isAnyExcludes () { return !!ExcludeUtil._excludes?.length; }\n`,
		position: "replace",
		text: `\tstatic isAnyExcludes () { return !!ExcludeUtil._excludes?.length || !!globalThis.FaleriaUtil?.getSiteExcludes().length; } // FaleriaTools\n`,
	},
	// endregion

	// region "Faleria" source filter group (js/utils.js `SourceUtil`)
	{
		name: "SourceUtil: FILTER_GROUP_FALERIA constant",
		files: ["js/utils.js"],
		anchor: `\tstatic FILTER_GROUP_HOMEBREW = 5;\n`,
		position: "after",
		text: `\tstatic FILTER_GROUP_FALERIA = 6; // FaleriaTools\n`,
	},
	{
		name: "SourceUtil: getFilterGroup -> Faleria",
		files: ["js/utils.js"],
		anchor: `\t\tif (typeof PrereleaseUtil !== "undefined" && PrereleaseUtil.hasSourceJson(source)) return SourceUtil.FILTER_GROUP_PRERELEASE;\n`,
		position: "before",
		text: `\t\tif (globalThis.FaleriaUtil?.isFaleriaSource(source)) return SourceUtil.FILTER_GROUP_FALERIA; // FaleriaTools\n`,
	},
	{
		name: "SourceUtil: getFilterGroupName -> Faleria",
		files: ["js/utils.js"],
		anchor: `\t\t\tcase SourceUtil.FILTER_GROUP_HOMEBREW: return "Homebrew";\n`,
		position: "after",
		text: `\t\t\tcase SourceUtil.FILTER_GROUP_FALERIA: return "Faleria"; // FaleriaTools\n`,
	},
	// endregion

	// region "Faleria" source filter group (filter UI)
	{
		name: "SourceFilter: colored dot on source pills",
		files: ["js/filter/filter/filter-filter-source.js"],
		anchor: `\t\t\tclazz: "ve-fltr__pill",\n\t\t\tchildren: [\n`,
		position: "after",
		text: `\t\t\t\t...[globalThis.FaleriaUtil?.getSourcePillDot?.(item)].filter(Boolean), // FaleriaTools\n`,
	},
	{
		name: "SourceFilter: Faleria pill icon",
		files: ["js/filter/filter/filter-filter-source.js"],
		anchor: `\t\t\tcase SourceUtil.FILTER_GROUP_HOMEBREW: return \`<span title="(Homebrew)" class="glyphicon glyphicon-glass"></span>\`;\n`,
		position: "after",
		text: `\t\t\tcase SourceUtil.FILTER_GROUP_FALERIA: return \`<span title="(Faleria)" class="glyphicon glyphicon-tower"></span>\`; // FaleriaTools\n`,
	},
	{
		name: "SourceFilter: Faleria button",
		files: ["js/filter/filter/filter-filter-source.js"],
		anchor: `\t\tconst hkIsButtonsActive = () => {\n`,
		position: "before",
		text: `\t\t// FaleriaTools
		const btnFaleria = veE({
			tag: "button",
			clazz: \`ve-btn ve-btn-default ve-w-100 \${opts.isMulti ? "ve-btn-xxs" : "ve-btn-xs"}\`,
			title: \`Select Faleria sources. SHIFT to add to existing selection; ALT to intersect\`,
			html: \`Faleria\`,
			click: evt => this._doSetPinsFaleria({isAdditive: evt.shiftKey, isIntersection: EventUtil.isAltOptionKey(evt)}),
		});

`,
	},
	{
		name: "SourceFilter: show Faleria button only when needed",
		files: ["js/filter/filter/filter-filter-source.js"],
		anchor: `\t\t\tbtnHomebrew.vee.toggleClass("ve-hidden", !hasBrew);\n`,
		position: "after",
		text: `
			// FaleriaTools
			const hasFaleria = Object.keys(this.__state).some(src => SourceUtil.getFilterGroup(src) === SourceUtil.FILTER_GROUP_FALERIA);
			btnFaleria.vee.toggleClass("ve-hidden", !hasFaleria);
`,
	},
	{
		name: "SourceFilter: add Faleria button to button group",
		files: ["js/filter/filter/filter-filter-source.js"],
		anchor: `\t\t\t\tbtnHomebrew,\n`,
		position: "before",
		text: `\t\t\t\tbtnFaleria, // FaleriaTools\n`,
	},
	{
		name: "SourceFilter: 'Select All Faleria Sources' menu item",
		files: ["js/filter/filter/filter-filter-source.js"],
		anchor: `\t\t\tnew ContextUtil.Action(\n\t\t\t\t"Select All Homebrew Sources",\n`,
		position: "before",
		text: `\t\t\tnew ContextUtil.Action( // FaleriaTools
				"Select All Faleria Sources",
				(evt) => this._doSetPinsFaleria({isAdditive: evt.shiftKey, isIntersection: EventUtil.isAltOptionKey(evt), isExclusive: EventUtil.isCtrlMetaKey(evt)}),
				{title: this.constructor._TITLE_CONTEXT_SOURCE_SET},
			),
`,
	},
	{
		name: "SourceFilter: _doSetPinsFaleria",
		files: ["js/filter/filter/filter-filter-source.js"],
		anchor: `\t_doSetPinsHomebrew (opts) {\n`,
		position: "before",
		text: `\t// FaleriaTools
	_doSetPinsFaleria (opts) {
		this._doSetPins({...opts, fnIsMatch: k => SourceUtil.getFilterGroup(k) === SourceUtil.FILTER_GROUP_FALERIA});
	}

`,
	},
	{
		name: "PageFilterBase: Faleria sources selected by default",
		files: ["js/filter/filter-page-filter-base.js"],
		anchor: `\t\treturn SourceUtil.getFilterGroup(val) === SourceUtil.FILTER_GROUP_STANDARD\n`,
		position: "after",
		text: `\t\t\t|| SourceUtil.getFilterGroup(val) === SourceUtil.FILTER_GROUP_FALERIA // FaleriaTools\n`,
	},
	// endregion
];

const root = process.cwd();
if (!fs.existsSync(path.join(root, "package.json"))) throw new Error("Run from the repository root.");

// Redirect page: upstream generates `5etools.html`; we serve `faleriatools.html` instead.
if (fs.existsSync("5etools.html")) {
	fs.renameSync("5etools.html", "faleriatools.html");
	console.log("Renamed 5etools.html -> faleriatools.html");
}

const files = execSync("git ls-files -co --exclude-standard", {encoding: "utf8"})
	.split("\n")
	.map(f => f.trim())
	.filter(Boolean)
	.filter(f => EXTS.has(path.extname(f)))
	.filter(f => !EXCLUDE_DIRS.some(d => f.startsWith(d)))
	.filter(f => !EXCLUDE_FILES.has(f))
	.filter(f => fs.existsSync(f));

const counts = Object.fromEntries(RULES.map(r => [r.name, 0]));
let filesChanged = 0;

for (const f of files) {
	const orig = fs.readFileSync(f, "utf8");
	let txt = orig;
	for (const rule of RULES) {
		if (rule.files && !rule.files(f)) continue;
		txt = txt.replace(rule.find, (...args) => {
			counts[rule.name]++;
			if (typeof rule.replace === "function") return rule.replace(...args);
			// Expand $1.. groups manually, since we're using a callback
			return rule.replace.replace(/\$(\d)/g, (_, i) => args[Number(i)] ?? "");
		});
	}
	if (txt !== orig) {
		fs.writeFileSync(f, txt, "utf8");
		filesChanged++;
	}
}

console.log(`\nBranding applied to ${filesChanged} file(s). Replacements per rule:`);
for (const [name, n] of Object.entries(counts)) console.log(`${String(n).padStart(5)}  ${n === 0 ? "(!) " : ""}${name}`);
console.log(`\nRules marked (!) matched nothing: fine on a re-run, but on a fresh upstream checkout check whether upstream changed that text.`);

// region Hooks
let isHookProblem = false;
console.log(`\nCode hooks (applied / already present / anchor missing):`);
for (const hook of HOOKS) {
	const isExplicit = Array.isArray(hook.files);
	const hookFiles = isExplicit ? hook.files : files.filter(hook.files);
	let nApplied = 0;
	let nPresent = 0;
	const missing = [];
	const ambiguous = [];

	for (const f of hookFiles) {
		if (!fs.existsSync(f)) { missing.push(f); continue; }
		const txt = fs.readFileSync(f, "utf8");
		if (txt.includes(hook.text)) { nPresent++; continue; }

		const ix = txt.indexOf(hook.anchor);
		if (!~ix) { if (isExplicit) missing.push(f); continue; }
		if (txt.indexOf(hook.anchor, ix + 1) !== -1) { ambiguous.push(f); continue; }

		const out = hook.position === "before"
			? txt.slice(0, ix) + hook.text + txt.slice(ix)
			: hook.position === "after"
				? txt.slice(0, ix + hook.anchor.length) + hook.text + txt.slice(ix + hook.anchor.length)
				: txt.slice(0, ix) + hook.text + txt.slice(ix + hook.anchor.length);
		fs.writeFileSync(f, out, "utf8");
		nApplied++;
	}

	const isProblem = missing.length || ambiguous.length || (nApplied + nPresent === 0);
	if (isProblem) isHookProblem = true;
	console.log(`${String(nApplied).padStart(5)} /${String(nPresent).padStart(4)} /${String(missing.length).padStart(3)}  ${isProblem ? "(!) " : ""}${hook.name}`);
	if (missing.length) console.log(`         anchor missing in: ${missing.join(", ")}`);
	if (ambiguous.length) console.log(`         anchor not unique in: ${ambiguous.join(", ")}`);
}
if (isHookProblem) {
	console.log(`\n(!) Some hooks could not be applied: upstream changed the anchored code. Update HOOKS in node/faleria-patch.js.`);
	process.exitCode = 1;
}
// endregion
