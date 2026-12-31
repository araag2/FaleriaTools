# CLAUDE.md

FaleriaTools is a fork of **5etools, 2024 edition** (`5etools-mirror-3/5etools-src`, versions `2.x`), which holds both the 2014 ("classic") and the 2024 books. Until December 2026 it was based on the 2014-only `5etools-2014-src` (versions `1.2xx`); the git history before the switch is that fork. Both editions of a book (e.g. PHB'14 and PHB'24) are shown side by side on purpose. Sources that are new in the 2024 edition were switched off in `faleria-config.json` when the fork moved; they stay available, turned on per book in the Source Manager. It differs from upstream in two ways: branding ("5etools" → "FaleriaTools") and a few Faleria features (site-wide source on/off, custom books, a "Faleria" source filter group). Changes to upstream files are made by a re-runnable patch script; the Faleria logic and content live in our own files.

## Public repository: never commit secrets or private info

`araag2/FaleriaTools` and its GitHub Pages site are **public**. Every commit is world-readable, and so is everything in history.
- Never commit API keys, tokens, passwords, credentials, `.env` files, certificates or private keys.
- Never commit personal information such as email addresses, real names (beyond the existing git author), or local machine paths.
- Before committing, review `git diff --cached` for anything like this. If a secret was ever pushed, it must be rotated: removing it in a later commit is not enough, because it stays in history.

## Remotes

| Remote | URL | Purpose |
|---|---|---|
| `origin` | `https://github.com/araag2/FaleriaTools.git` | This fork. GitHub Pages serves its `main` branch. |
| `upstream` | `https://github.com/5etools-mirror-3/5etools-src.git` | Source of truth for code and data (2024 edition). |

If `upstream` is missing or still points to `5etools-2014-src`: `git remote add upstream https://github.com/5etools-mirror-3/5etools-src.git` (or `git remote set-url upstream <url>`), then `git remote set-url --push upstream no-push-to-upstream`

Always push to `origin` (for example `git push origin main`). We have no write access to `upstream`, so its push URL is deliberately invalid.

## Local environment gotchas

**macOS:** nothing special. Node 24 is the default there, so leave out `volta run --node 24` and `--engine-strict=false` in the commands below, and write `python3` instead of `python`. The rest of this section is about the Windows machine.

- **The repo path contains `&` (`D&D`).** This breaks npm's cmd.exe shims and lifecycle scripts:
  - Install with `npm ci --ignore-scripts --engine-strict=false`. Plain `npm ci` fails in a postinstall step.
  - `npm run <x>` works when the script is a plain `node node/...` command. It fails when the script calls a `node_modules/.bin` binary (`eslint`, `vet-eslint`, `http-server`, `jest`, `sass`). Call the binary through node instead (see below).
- **Node ≥ 24 is required** (`engines` in `package.json`; the code uses `RegExp.escape`). The machine default is Node 22, and Volta is installed. Prefix commands with `volta run --node 24`, for example `volta run --node 24 node test/test-all.js`. Do not `volta pin`, because that rewrites `package.json`.
- `.npmrc` has `engine-strict=true`. That is why the install command needs `--engine-strict=false` when it runs under Node 22.
- `volta run` goes through a cmd.exe shim, so a command-line **argument** containing the repo path is split at the `&`. Run scripts from the repo root with relative paths, or resolve paths inside the script from `process.cwd()`.
- Python 3.13 is installed (`python`, `py`, `pyw`). Run Python on files that aren't ours with `python -I`.

## Common commands (from repo root)

```bash
# Install deps
npm ci --ignore-scripts --engine-strict=false

# Serve locally at http://localhost:5050 (same as `npm run serve:dev`)
volta run --node 24 node node_modules/http-server/bin/http-server -c-1 --cors --port 5050

# Regenerate HTML pages from node/generate-pages/ templates
volta run --node 24 node node/generate-pages.js

# Regenerate everything derived from data/ (data/generated/*, pages, search/ index)
volta run --node 24 node node/generate-all.js

# Data tests
volta run --node 24 node test/test-all.js

# Lint specific JS files (`npm run test:js` lints everything via vet-eslint)
volta run --node 24 node node_modules/5etools-utils/bin/lint-js.js <files...>
```

## GitHub Pages deployment

- Pages is configured in **legacy mode**: branch `main`, folder `/`. URL: https://araag2.github.io/FaleriaTools/
- There is **no build step**. Pages serves the committed files as they are. Pushing to `main` deploys, so everything the site needs must be committed:
  - The generated `*.html` pages at the root and in `bestiary/`, `items/` and `spells/`.
  - `data/generated/*`.
  - `search/*.json` (the search index).
- Never hand-edit a generated `*.html` page. Edit the template in `node/generate-pages/` (`template/**.hbs` and `generate-pages-page-generator-config*.js`), run `node node/generate-pages.js`, and commit both.
- After changing anything in `data/`, run `node node/generate-all.js`. This keeps the search index and generated data in sync.
- **Pages site notes:**
  - **Images:** `img/` is gitignored, so official images (tokens, pictures, the bestiary stat block texture) come from upstream's image repo: hooks in `node/faleria-patch.js` set `DEPLOYED_IMG_ROOT` to `https://raw.githubusercontent.com/5etools-mirror-3/5etools-img/main/` (as upstream's `.github/set-img-root.sh` does) and point the texture in `css/bestiary.css`/`scss/bestiary.scss` there. Custom books' pictures live in `homebrew/images/`. A custom creature must not have `hasToken` (it would look for a token that doesn't exist); a copy of an official creature uses `token: {name, source}` to show the original's token, which the editor adds.
  - **Service worker:** `sw.js` and `sw-injector.js` are gitignored build outputs (`npm run build:sw:prod`). On Pages the `sw-injector.js` request 404s, which is harmless: the site still works, just without offline caching. The character app has a service worker of its own, only for `characters/`.
- **Keep `IS_DEPLOYED = undefined` in `js/utils.js`.** Local homebrew (`homebrew/index.json`, which holds the custom Faleria books) only loads when it is undefined. Never run `.github/set-deployed-flag.sh` on `main`.
- `.github/workflows/main.yml` and `pages.yml` come from upstream and only run on `v*` tag pushes. `main.yml` builds Docker images for the upstream org and is not useful for this fork. Do not push version tags to `origin` unless the user wants those workflows to run.

## Faleria features

| File | Owner | What it is |
|---|---|---|
| `faleria-config.json` | ours | `disabledSources` (whole books hidden site-wide for every visitor), `faleriaSources` (custom books shown under the "Faleria" filter group) and `disabledEntries` (parts of books hidden site-wide: `{category, source}` for a section, `{category, source, name, ...hash fields}` for one entry) and `sourceColors` (`{ID: "#rrggbb"}`, colors that replace an official book's default). Custom books keep their color in their own file (`_meta.sources[].color`, hex without `#`, applied by upstream's BrewUtil). Source IDs are matched case-insensitively, except in `sourceColors` (CSS class names are case-sensitive: use the exact ID). |
| `homebrew/index.json` | ours (upstream ships an empty one) | `toImport`: list of custom book files the site loads automatically. |
| `homebrew/<ID>.json` | ours | One 5etools homebrew file per custom book (`_meta.sources[0].json` = the book's ID, `edition: "classic"`). Spells, items, monsters, … go in the same file as top-level arrays (`spell`, `item`, `monster`, …), each entity with `"source": "<ID>"`. |
| `js/faleria.js` | ours | `FaleriaUtil`: loads the config; `isFaleriaSource`, `isDisabledSource`, `getSiteExcludes`, `getSourcePillDot`, and weights in lb or kg. Injects `sourceColors` as CSS inside upstream's `vetools` layer, with a more specific selector (`html .ve-source__ID`): `!important` in a layer beats unlayered `!important`, so an unlayered override would lose. Loaded on every page right after `js/utils.js`. |
| `js/aspirations.js`, `js/filter-aspirations.js`, `node/generate-pages/generate-pages-page-generator-config-faleria.js` | ours | The page "Classes - Aspirations" (`aspirations.html`, generated like the others): its list, its filters and its template config. |
| `node/faleria-patch.js` | ours | Branding rules + code hooks into upstream files (see below). |
| `tools/` | ours | The **Faleria Editor**: a local web app (`tools/editor/`, plain ES modules) with a small Python server (`tools/server.py`, stdlib only) that edits the custom books and `faleria-config.json`. Start it with `tools/faleria-editor.bat`; `faleria-content.bat` and `faleria-manager.bat` open the same app. **How it is built, and how to add a type or a form, is in [`tools/CLAUDE.md`](tools/CLAUDE.md): read that before changing it.** User guide: `tools/README.md`. Tests: `tools/tests/`. The user commits and pushes what it changes. |
| `characters/` | ours | **Faleria Characters**: the character creator and sheet for players, and the encounter tracker for the DM (`characters/#encounters`). It is a page of the site with its own offline use (`characters/offline.js`). How it is built: [`characters/CLAUDE.md`](characters/CLAUDE.md). It shares `tools/shared/` with the editor. |

**Terminology:** the site shows races as **"Mortal Types"**. The rules in `RULES` (region "Faleria terminology") change only labels: the nav menu, page title (template config), home page tile, `UrlUtil.PG_TO_NAME` and the search category name. URLs (`races.html`), data props (`race`, `subrace`), filters and the editor keep "race". Never hand-edit `races.html`; regenerate it.

How the hooks work (all in `node/faleria-patch.js` → `HOOKS`, every inserted line is marked `// FaleriaTools`):
- **Disabled sources:** `ExcludeUtil` (`js/utils.js`) awaits `FaleriaUtil.pInit()` and adds `{hash: "*", category: "*", source}` rows to its lookup cache, but never to the user's saved blocklist. `isExcluded`'s early return and `isAnyExcludes()` also count these site excludes; without that, upstream skips exclusion checks when the user's own blocklist is empty. `disabledEntries` rows become blocklist rows in `FaleriaUtil.getSiteExcludes()`: no name → `hash: "*"`; otherwise the hash comes from `UrlUtil.URL_TO_HASH_BUILDER[category]`, as on the blocklist page. So the config stores only readable fields; `hideKeys` of a type in `tools/editor/types/` lists the extra ones (subclass, class features, deity). Subraces are stored as `race` rows named "Race (Subrace)", which is how the site lists them. A hidden race also hides its "Race (Base)" list entry, which the site adds for races that have subraces. Upstream already uses whole-source exclusion to drop a source from lists, search and source filters. The data is still downloaded; it is only hidden.
- **Faleria group:** `SourceUtil.FILTER_GROUP_FALERIA = 6` (`js/utils.js`) is returned by `getFilterGroup` for tagged sources, before the homebrew check. In `js/filter/filter/filter-filter-source.js` it gets a tower icon, a "Faleria" quick-select button (shown only when such sources exist), a "Select All Faleria Sources" menu item and `_doSetPinsFaleria`. `js/filter/filter-page-filter-base.js` selects it by default.
- **Menus:** hooks in `js/navigation.js` add the links to `characters/`, first in the Player menu, and to its encounter tracker, first in the Dungeon Master menu.
- **Aspirations** are stored as character creation options (`charoption`) of the kind "Aspiration", as the site has no type for them. `FaleriaUtil.initAspirations()` registers their page, hash and search category, and the hooks take them off the other options' page and out of its search category. Old links (`charcreationoptions.html#…`) lead to the new page.
- **Soulamancy** (`"school": "S"`) is a school of magic of Faleria, registered by `FaleriaUtil.initSchools()`. The editor and the character app list it in `types/spell.js` and `model/choices.js`, and its icon is in `tools/shared/symbols.js`; `tools/tests/faleria.test.mjs` checks that they agree. Add other schools the same way.
- **Paragraphs** after the first one in "Name. Text" blocks are indented by upstream. `FaleriaUtil` switches that off for the custom books only, with CSS. A writer who wants an indent starts the paragraph with spaces, which the editor stores as an em space.
- **Conditions of custom books:** entries name conditions without a book ("dazed"). A hook in the list of condition immunities adds it (`FaleriaUtil.getConditionUid`), as the site would link to the PHB. The editor offers them in `conditionList` (`types/base.js`), and the character app gets them from `books.conditions()`.
- **Armor:** `dexterityMax: 0` means that Dexterity isn't added. A hook hides the "+ Dex" then, which upstream shows for light and medium armor in any case.
- **Faleria counts** 1 lb as 0.45 kg, 5 ft. (a square) as 1.5 m, 1 inch as 2.5 cm, 1 mile as 1.5 km and 1 gallon as 4 liters. The data keeps the usual units, and only what is shown is converted.
- **Distances:** the last item of the menu goes from feet to meters to both. `getDistanceText` rewrites the texts on the page, also those that come later (a `MutationObserver`), and keeps the originals to switch back. Nothing in the data or in the site's code has to know about it. What is picked is in `localStorage` (`faleria-distance-unit`), shared with the character app and the editor's preview, which use the same functions.
- **What the format has no place for** is in `foundryFlags.faleria` of an entry, which the editor writes. For the site: `damageTypes` (more types that the player can choose from, letters as in `dmgType`), `armorCategory` ("woven", "mail", "plated" or any other), `toolCategory` ("crafting", "harvesting", "activity"), and `statBonuses` of a race (`[{"con": 3}]`, instead of its usual ones). Hooks show them in stat blocks and in the filter of the items page. The character app has more of them, see `characters/CLAUDE.md`. Official tools have a category too: artisan's tools and the poisoner's kit are for crafting, the herbalism kit for harvesting, all others for activities. `getItemCategory` and `characters/model/item-kinds.js` both say so, and `faleria.test.mjs` compares them.
- **Ammunition:** `ammoType` of a weapon is upstream's field, which the site doesn't show. A hook does for custom books.
- **Subraces with ability scores of their own** next to a race with another number of ways to raise them: upstream fails to merge the two, so `prepareSubrace` makes room for them first.
- **Weights:** the data has pounds. `FaleriaUtil` shows them in lb or kg, never oz: `getWeightText` through a hook in `Parser.itemWeightToFull`, and `getWeightHtml` in stat blocks, where a click switches the unit. The items page has lb/kg buttons (`addWeightSwitches`), and its lists and weight filter follow at once. What is picked is in `localStorage` (`faleria-weight-unit`), shared with the character app and the editor's preview, which have the same conversion in `tools/shared/weight.js` (`weight.test.mjs` compares the two).
- **Source colors:** the site's default book colors are `.ve-source__ID{color:…}` rules in `css/main.css` (the Source Manager reads them from there to show defaults). A hook in `SourceFilter._getPill` adds `FaleriaUtil.getSourcePillDot(item)` (a "●" with the source's class) to every source filter pill.
- All hooks call `globalThis.FaleriaUtil?.…`, so the site works unchanged if `js/faleria.js` or the config is missing.
- New behaviour in upstream files should become a new hook (or rule). Hand edits are lost on the next sync. Put the logic in our own files and keep hooks to a line or two.

Test the hooks without a browser: import `js/parser.js`, `js/utils.js` and `js/faleria.js` in a Node 24 script (stub `globalThis.FilterItem ??= class {}`), set `FaleriaUtil._disabledSources` / `_faleriaSources`, then check `ExcludeUtil.isExcluded(...)` and `SourceUtil.getFilterGroup(...)`.

## Syncing with upstream (the fork policy)

The fork is **upstream + `node/faleria-patch.js` + our own files** (the "ours" rows above, plus `CLAUDE.md`). Re-sync procedure:

```bash
git fetch upstream --tags
git checkout -b sync/upstream-vX.Y.Z upstream/main      # fresh upstream tree
git checkout main -- CLAUDE.md node/faleria-patch.js node/generate-pages/generate-pages-page-generator-config-faleria.js js/faleria.js js/aspirations.js js/filter-aspirations.js aspirations.html faleria-config.json homebrew tools characters   # bring our files across (homebrew/ overwrites upstream's empty index)
node node/faleria-patch.js                               # branding + hooks; rules marked (!) or a non-zero exit need fixing
volta run --node 24 node node/generate-pages.js          # must produce NO further diff (templates == HTML)
volta run --node 24 node test/test-all.js
volta run --node 24 node --test tools/tests/*.test.mjs characters/tests/*.test.mjs   # the editor uses the site's code and data
git add -A && git commit -m "Sync with upstream vX.Y.Z + FaleriaTools patches"
git merge -s ours main -m "Merge old main (superseded by upstream vX.Y.Z sync)"  # lets main fast-forward, no force-push
git checkout main && git merge --ff-only sync/upstream-vX.Y.Z
```

- Before the tests, install the packages again if `package-lock.json` changed (see "Install deps"). With older ones, linting fails because `lint-js.js` is missing.
- After a sync, new upstream books are switched on unless listed in `disabledSources`. Ask the user whether new books should start switched off.
- Patch rules should match both editions' wording where they differ (e.g. "Races"/"Species", `5etools-src`/`5etools-2014-src` URLs).
- `node/faleria-patch.js` is idempotent. It prints a replacement count for each branding rule and `applied / already present / anchor missing` for each hook, and it exits 1 if a hook can't be applied. On a fresh upstream tree, update a failing rule's regex or a hook's anchor rather than hand-editing files.
- Leave these alone. They are functional identifiers, not branding: `{@5etools…}` render tags, `<!--5ETOOLS_*-->` build markers, `5etools.*` extension message types, the `5etools-utils` package, `package.json` `"name"`, SCSS `util-5etools` modules, the wiki.tercept.net help links, ad IDs, `5e.tools` URLs in `open-search.xml`, and anything under `data/`.
- `5etools.html` is renamed to `faleriatools.html` (a redirect page to `index.html`).
- Faleria content never goes in `data/`. It goes in `homebrew/`, so upstream syncs can't touch it.

## Code layout (brief)

- `*.html`: one generated page per tool (spells, bestiary, items, dmscreen, …).
- `js/`: all client code, as plain ES modules with no bundler. `js/utils.js` holds the globals (`VERSION_NUMBER`, `IS_DEPLOYED`, `DEPLOYED_IMG_ROOT`). `js/render.js` is the entry renderer, and `js/parser.js` maps source codes to names.
- `data/`: all game content as JSON, with per-category `index.json` files that list the source files.
- `node/`: build and generation scripts. Page templates live in `node/generate-pages/`.
- `scss/` → `css/`: compiled with `npm run build:css` (sass). The compiled CSS is committed.
- `test/`: data integrity tests (`test-all.js`) and jest unit tests.
- `tools/`: the Faleria Editor, see [`tools/CLAUDE.md`](tools/CLAUDE.md). Other tools of ours go here too. JSON files are written with tab indent, LF and a trailing newline.
  - Homebrew JSON written by our tools must pass the brew schema: `volta run --node 24 node node_modules/5etools-utils/bin/test-json-brew.js <file>` (pass a path without `&`, e.g. a copy in a temp folder). For example, the schema rejects `"weapon": true` on homebrew items.
  - To check the site in a real browser without a GUI, drive headless Edge (`C:/Program Files (x86)/Microsoft/Edge/Application/msedge.exe --headless=new --remote-debugging-port=...`) over CDP with Node 24's built-in `WebSocket`. `--dump-dom` prints nothing from Git Bash/PowerShell, and `--screenshot` fires before the page has loaded its data. Never take desktop screenshots: they capture the user's other windows.
