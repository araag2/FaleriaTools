# CLAUDE.md

FaleriaTools is a fork of **5etools, 2014 edition** (`5etools-mirror-3/5etools-2014-src`, versions `1.2xx`). It is **not** the 2024 `5etools-src` (versions `2.x`). The only difference from upstream is branding ("5etools" → "FaleriaTools"), and that branding is applied by a script.

## Public repository: never commit secrets or private info

`araag2/FaleriaTools` and its GitHub Pages site are **public**. Every commit is world-readable, and so is everything in history.
- Never commit API keys, tokens, passwords, credentials, `.env` files, certificates or private keys.
- Never commit personal information such as email addresses, real names (beyond the existing git author), or local machine paths.
- Before committing, review `git diff --cached` for anything like this. If a secret was ever pushed, it must be rotated: removing it in a later commit is not enough, because it stays in history.

## Remotes

| Remote | URL | Purpose |
|---|---|---|
| `origin` | `https://github.com/araag2/FaleriaTools.git` | This fork. GitHub Pages serves its `main` branch. |
| `upstream` | `https://github.com/5etools-mirror-3/5etools-2014-src.git` | Source of truth for code and data. |

If `upstream` is missing: `git remote add upstream https://github.com/5etools-mirror-3/5etools-2014-src.git && git remote set-url --push upstream no-push-to-upstream`

Always push to `origin` (for example `git push origin main`). We have no write access to `upstream`, so its push URL is deliberately invalid.

## Local environment gotchas (Windows, this machine)

- **The repo path contains `&` (`D&D`).** This breaks npm's cmd.exe shims and lifecycle scripts:
  - Install with `npm ci --ignore-scripts --engine-strict=false`. Plain `npm ci` fails in a postinstall step.
  - `npm run <x>` works when the script is a plain `node node/...` command. It fails when the script calls a `node_modules/.bin` binary (`eslint`, `vet-eslint`, `http-server`, `jest`, `sass`). Call the binary through node instead (see below).
- **Node ≥ 24 is required** (`engines` in `package.json`; the code uses `RegExp.escape`). The machine default is Node 22, and Volta is installed. Prefix commands with `volta run --node 24`, for example `volta run --node 24 node test/test-all.js`. Do not `volta pin`, because that rewrites `package.json`.
- `.npmrc` has `engine-strict=true`. That is why the install command needs `--engine-strict=false` when it runs under Node 22.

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
- **Known limitations of the Pages site** (inherited from upstream defaults, not bugs we introduced):
  - **Images:** `img/` is gitignored and `DEPLOYED_IMG_ROOT` in `js/utils.js` is `undefined`, so images 404. One fix is to set `globalThis.DEPLOYED_IMG_ROOT = "https://raw.githubusercontent.com/5etools-mirror-3/5etools-2014-img/main/";`. Only do this if the user asks, because it is a divergence from upstream that the rebrand script would then need to carry.
  - **Service worker:** `sw.js` and `sw-injector.js` are gitignored build outputs (`npm run build:sw:prod`). On Pages the `sw-injector.js` request 404s, which is harmless: the site still works, just without offline caching.
- `.github/workflows/main.yml` and `pages.yml` come from upstream and only run on `v*` tag pushes. `main.yml` builds Docker images for the upstream org and is not useful for this fork. Do not push version tags to `origin` unless the user wants those workflows to run.

## Syncing with upstream (the fork policy)

The fork must stay **upstream + branding only**. Custom features and data, such as the old character creator, homebrew sources and CSV converters, are not kept in this tree. Re-sync procedure:

```bash
git fetch upstream --tags
git checkout -b sync/upstream-vX.Y.Z upstream/main      # fresh upstream tree
git checkout main -- node/faleria-rebrand.js CLAUDE.md   # bring fork tooling across
node node/faleria-rebrand.js                             # apply branding; check the per-rule counts
volta run --node 24 node node/generate-pages.js          # must produce NO further diff (templates == HTML)
volta run --node 24 node test/test-all.js
git add -A && git commit -m "Sync with upstream vX.Y.Z + FaleriaTools rebrand"
git merge -s ours main -m "Merge old main (superseded by upstream vX.Y.Z sync)"  # lets main fast-forward, no force-push
git checkout main && git merge --ff-only sync/upstream-vX.Y.Z
```

- `node/faleria-rebrand.js` is the single source of truth for branding. It is idempotent and prints a replacement count for each rule. On a fresh upstream tree, a rule marked `(!)` means upstream changed that text. Update the rule's regex instead of hand-editing files.
- Branding to fix should become a new rule in that script. Hand edits would be lost on the next sync.
- Leave these alone. They are functional identifiers, not branding: `{@5etools…}` render tags, `<!--5ETOOLS_*-->` build markers, `5etools.*` extension message types, the `5etools-utils` package, `package.json` `"name"`, SCSS `util-5etools` modules, the wiki.tercept.net help links, ad IDs, `5e.tools` URLs in `open-search.xml`, and anything under `data/`.
- `5etools.html` is renamed to `faleriatools.html` (a redirect page to `index.html`).

## Code layout (brief)

- `*.html`: one generated page per tool (spells, bestiary, items, dmscreen, …).
- `js/`: all client code, as plain ES modules with no bundler. `js/utils.js` holds the globals (`VERSION_NUMBER`, `IS_DEPLOYED`, `DEPLOYED_IMG_ROOT`). `js/render.js` is the entry renderer, and `js/parser.js` maps source codes to names.
- `data/`: all game content as JSON, with per-category `index.json` files that list the source files.
- `node/`: build and generation scripts. Page templates live in `node/generate-pages/`.
- `scss/` → `css/`: compiled with `npm run build:css` (sass). The compiled CSS is committed.
- `test/`: data integrity tests (`test-all.js`) and jest unit tests.
