# The Faleria Editor

A web page (`editor/`) and a small local server (`server.py`) that edit `homebrew/` and `faleria-config.json`. Plain ES modules: no framework, no build step, no packages. Users only need Python 3.9+; developers also need Node 24 for the tests. `README.md` is the user guide: keep it in step with what users see.

```bash
python tools/server.py [--tab sources] [--no-window] [--port N] [--books FOLDER]   # or double-click faleria-editor.bat
volta run --node 24 node --test tools/tests/*.test.mjs                             # about 5 seconds
node node_modules/5etools-utils/bin/lint-js.js tools/shared/*.js tools/editor/*.js tools/editor/types/*.js tools/tests/*.mjs
```

Never try things out on the real books: copy `homebrew/` and `faleria-config.json` to a temporary folder and pass it with `--books`.

## How to add a type, or give one a form

A type is one file in `editor/types/` and one line in the list in `types/index.js`. That gives it a place in the list, search, filters, New, import, copy, hide, the form and the preview. `types/index.js` has types that are edited as JSON for now (`noForm`): replace the line to give one a form.

```js
import {field, integer, list, text} from "../fields.js";
import {description, loreSection, makeType, nameField, section} from "./base.js";

export const recipe = makeType({
	prop: "recipe", // its key in a book file
	label: "Recipe",
	plural: "Recipes",
	files: ["data/recipes.json"], // where the official ones are
	sections: [
		section("Basics", [nameField, field("type", "Kind", text), field("time", "Minutes", integer), field("dishTypes", "Dishes", list(["soup", "bread"]))]),
		section("Description", [description()]),
		loreSection,
	],
	template: {type: "Stew", entries: ["Describe the dish."]}, // a new one, without name and source
	info: ent => ent.type ?? "", // the small text in the list
});
```

- Everything a type can define is listed above `makeType` in `types/base.js`. Where a type differs, it overrides a function there. Don't add `if (prop === "...")` elsewhere.
- `types/simple.js` has a shorter way for types with a name, a description and a few fields.
- `types/grants.js` has what races, feats, classes and backgrounds share: **ability score bonuses**, skills, languages, tools, weapons, armor, speeds. `types/picks.js` has "What players can pick" (any mix of proficiencies, or words of one's own) and senses of custom books, and `types/granted-spells.js` the spells that something gives, with levels and uses (`additionalSpells`). `types/options.js` has the dropdown lists, and `types/base.js` the lists of damage types and conditions (`damageList`, `conditionList`).
- `types/effects.js` is the section "In the character app": bonuses, uses and unarmed strikes, which the character app (`characters/`) counts with. They are stored in `foundryFlags.faleria`, which the format of the books leaves free and the site ignores. `inRules(field)` stores any field there: use it for what the format has no place for. Which keys there are is in the main `CLAUDE.md` (for the site) and in `characters/CLAUDE.md`.
- What a custom book adds is offered everywhere by itself: `ownWeapons`, `ownTools`, `ownArmorCategories` (`types/base.js`), `ownSenses` (`types/picks.js`), languages and conditions. Give a list `moreOptions`, which is asked for each time it opens, so a new weapon is there at once. The categories of armor and tools are in `../characters/model/item-kinds.js`, as the character app may only use its own files for its rules.
- `types/aspiration.js` stores a level 0 Aspiration as a character creation option (`charoption`) of the kind "Aspiration". Its data is in `foundryFlags.faleria.aspiration`, and its text is written from that at each change. Its proficiencies have the format that classes and backgrounds use, and `levelsUpTo` is a list of class refs ("Fighter|FBG").
- `tests/forms.test.mjs` tests every type by itself: each official and custom entry must go through the form unchanged. Add a test for what is special about yours.

**Fields** (`fields.js`): `field(key, label, codec, options)` shows one JSON key, and the codec says how: `text`, `number`, `integer`, `entries`, `choice` (fixed dropdown), `combo` (dropdown, or your own text), `list` (chips, picked or typed). `flag` is a checkbox, `blocks` a list of named texts, `reference` another entry. `group` is for inputs stored together, with its own `read` and `write`. With the option `follows: {id, get}`, a field takes a new value when another one changes, such as the Dexterity of armor when its type does.
- `read` returns `CUSTOM` for anything the form can't show. Such a value is kept untouched. Never guess.
- Only changed fields are written, so opening and saving an entry changes nothing.
- `write` throws a `FormError` with a message for the user if something isn't valid.
- Prefer `combo` and `list` with options over plain `text`: users want a dropdown that also takes their own values.

A new kind of input is one function in `widgets` in `widgets.js`. `rows` is for a list of lines with several inputs each, such as the spells and "What players can pick". A section that needs a drawing of its own has a `layout` there.

## What is where

| File (in `editor/`) | What it does |
|---|---|
| `store.js` | The only file that loads and saves. Another version of it, for example one that saves to GitHub, could make the editor work on a phone. |
| `books.js` | `Book`, and `Library` with every change to books and entries. Renames reach everything that refers to an entry (`pointers` of its type). Keeps `_meta.dependencies` in step, without which the site can't build copies. |
| `config.js`, `shared-file.js` | `faleria-config.json`: what is hidden, the Faleria group, colors. Changes wait for each other, and are applied again if the file changed meanwhile. |
| `database.js` | Everything there is, custom and official, as rows for lists and pickers. Official files are read once, when needed. |
| `copies.js` | Creatures based on another (`_copy`). The site's own code builds them; `pMakeCopy` stores only the differences. |
| `entry.js`, `fields.js` | The entry being edited; its form's values. |
| `import.js`, `hiding.js` | Reading entries from elsewhere; hiding with its questions and Undo. |
| `app.js`, `book-actions.js` | The window, and what users can do with entries and with books. |
| `list.js`, `sources.js`, `preview-pane.js`, `widgets.js`, `spell-lists.js`, `pickers.js`, `book-details.js` | The parts of the window, and the dialogs. |
| `style.css` | The editor's own styles. |
| `../shared/`: `dom.js`, `symbols.js`, `text.js`, `theme.js`, `weight.js`, `base.css` | Shared with the character app (`characters/`): helpers for elements, menus and questions; weights in lb and kg; icons and colors of skills, damage types and the like; text ↔ `entries`; the light and dark button, remembered for both apps; colors and controls. |
| `preview.html`, `preview.js` | A frame with the site's own code, which also builds copies, names books and links entries. Pass data to it as JSON: it doesn't recognise lists made in another window. |

`fields.js`, `books.js`, `config.js`, `../shared/text.js`, `../shared/weight.js` and everything in `types/` never touch the page, so tests run them in Node. `tests/site.mjs` loads the site's code there.

**Server:** it listens only on this computer. It writes only `homebrew/*.json`, `homebrew/images/` and `faleria-config.json`, and only with a key made at each launch. A save names the version it started from and is refused if the file changed since. It stops shortly after the last window closes.

## Good to know

- Files are written with tabs, LF and a newline at the end, like the site's own, so that a diff shows only what changed.
- Class and subclass features are separate entries in the files, linked by reference texts. `types/features.js` puts them together for editing (`_features`) and takes them apart again. Every official class comes back unchanged.
- To the site, a subrace is a race named "Race (Subrace)", which is also how it is hidden (`toHideRow`). One without a name is the race itself, such as Human.
- **Tables** are written as `| a | b |`, with `Table: Name` above them (`../shared/text.js`). A row such as `|:-1-:|-11-|` sets the widths and alignment of the columns, and is only shown for a table that differs from the usual. What can't be written like this stays as it is.
- Item properties can't be hidden. Mundane items (`baseitem`), item groups and templates (`magicvariant`) are listed under Items.
- An official creature's `hasToken` must not be copied: the site would look for a token that doesn't exist. Copies show the original's with `token: {name, source}`. `toOwn` of each type takes care of such things.
- Check a book with `volta run --node 24 node node_modules/5etools-utils/bin/test-json-brew.js <file>` (a copy in a folder without `&` in its path). Book IDs under 6 characters and `homebrew/images/` addresses always fail it, which is harmless. Other messages are real: for example, it refuses `"weapon": true` on an `item`.
- **Style:** one accent color, no grid lines, only what is needed is visible, and it follows the system's light or dark setting. Check changes at full, half and phone width, and in dark mode.
- **Speed:** opening an entry should stay under 0.1 seconds, also while searching all books.
