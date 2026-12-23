# Faleria Characters

A character creator and sheet for players: `characters/index.html` on the site, for computers and phones. Plain ES modules: no framework, no build step, no packages. It uses the site's own code and data, so players choose from exactly what the website shows. What is planned next is at the end.

```bash
volta run --node 24 node --test characters/tests/*.test.mjs   # about 10 seconds
```
To try it, serve the repository (see the main `CLAUDE.md`) and open `/characters/`. The Faleria Editor's server also serves it, with the books as they are being edited: `http://127.0.0.1:5051/characters/`.

## The main idea

A character file stores **decisions, not results** (`model/character.js`): what was picked, what happened in play, the items, and the player's own changes. `build(character, books)` makes the sheet from that, again after every change, in a few milliseconds. So a correction in a book reaches every character, and leveling down and up again brings the picks back.

Three small formats carry everything:
- **Choice** (`model/choices.js`): `{id, step, at, label, kind, count, options, picked}`, where `at` is the level it comes with. One component, `creator/choice.js`, draws them all. The `id` is where the picks are stored: never change how an id is made without an upgrade in `character.js`.
- **Bonus** (`model/bonuses.js`): `{to: "ac", value: "10 + dex + con", when: "no armor"}`. Instead of a `value`, it can have `dice: "1d4"`, `times: 2` or `mode: "advantage"`. A `Total` adds them up: `value`, `plusDice` and `mode`, which a roll uses by itself.
- **Uses**: `{max: "prof", per: "long"}`, with `short`, `long` or `dawn`. A long rest doesn't bring back what returns at dawn: that is "Pass dawn".

The books only describe in words what most features do. For official ones, `model/classes/` has the bonuses, uses, weapons, dice and points, one file per class with its subclasses, and `model/feats.js` the feats and fighting styles. The comment in `model/feature-rules.js` lists everything a rule can say, and `classes/help.js` has short ways to write what comes up often. For our own books the same is on the entry, in `foundryFlags.faleria`, which the Faleria Editor writes ("In the character app"). A feature without a rule still shows its text. To add one, find the feature's exact name and source, write its rule, and add its numbers to `features.test.mjs` or `subclasses.test.mjs`. Leave out what the books' own data already gives (many spells, resistances and proficiencies): `rules.test.mjs` finds what is double, misspelled, or belongs to nothing.

## What is where

| File | What it does |
|---|---|
| `app.js` | Starts, and shows what the address says: the list, `#<id>` a sheet, `#<id>/create/<step>` the creator, `#<id>/level` leveling up. |
| `session.js` | The open character. Everything changes through `session.change(fn)`: it builds, saves, draws again, and can be undone. `session.amend(fn)` adds to the last change, such as what the dice said. `session.look(fn)` is for how the player looks at it (`character.view`: open tab, folded groups, dice off), which undo leaves alone. |
| `store.js` | The only file that saves (in the browser, IndexedDB; a change that is too late for it when the page closes waits in `localStorage`). Online saving would go here. |
| `books.js`, `texts.js` | The only files that use the site's code: entries, and their texts, facts and pictures. Creatures are many, so `books.js` loads them per book, when they are first needed. |
| `model/` | The rules. Nothing here touches the page, so the tests run it in Node. `levels.js` adds and takes back levels, and compares two sheets to tell what is new. `play.js` has everything that happens in play (damage, rests, slots, items), `slots.js` where equipment is worn, `gear.js` what it does for a mount or companion, `buffs.js` the list of buffs and what conditions do, `summons.js` which creatures a spell brings and their numbers, `lasting.js` how buffs and creatures end, `round.js` combat, its log and movement, `attacks.js` what the character can attack with, `marks.js` the weapons picked for a feature, `infusions.js` the artificer's infusions, `shape.js` taking the form of a beast, `spellcasting.js` slots, points and spells, `activation.js` reads from a feature's text whether it takes an action, `dice.js` rolls, `layout.js` where the cards are. |
| `creator/` | `steps.js` lists the steps; one file for each kind of step. `class.js` is the class step: levels of one or more classes, hit points, and what each level brings. `level-up.js` is one more level from the sheet, with only what is new. |
| `sheet/` | `head.js` is the header, `cards.js` has the cards (`CARDS`) and draws a tab (which tab shows what is in `model/layout.js`), and there is one file for each kind of card. `arrange.js` is the mode to move cards and tabs, and `own-cards.js` has the cards that players make. `summons.js` is the Summons tab, and the panel that brings creatures. `hit-points.js` is shared by the character and its creatures. `browse.js` adds things from the books, `forms.js` has the fields for the player's own things, `uses.js` the points to tick off, `recover.js` getting slots back with a feature, `weapons.js` picks the weapon for a feature, `infusions.js` is the Infusions card. `use.js` is for doing something in play (`use`, `attack`): in combat, that also marks the action as used and writes the log. |
| `details.js` | The panel that shows a text, or where a number comes from (`showNumber`, where it can also be set by hand). With `draw` instead of `content`, it is drawn again after a change. |
| `marks.js` | Action, bonus action, reaction, free, concentration, ritual: the same shape, color and word everywhere. The shapes and colors are in `tools/shared/symbols.js`, kind `use`. |
| `looks.js` | The colors and icons that players can pick, for cards, tabs, features, items and the whole sheet. |
| `drag.js` | Dragging with the mouse, or with a finger after holding it. A place has `data-drop`. |
| `rolls.js` | Rolling, and the box with the result. `checkButton` and `diceButton` are numbers that roll; dice in the books' texts roll too. |
| `view.js`, `../tools/shared/` | Small parts of the page; the latter are shared with the editor. |
| `tests/` | `build.test.mjs` has numbers checked by hand against the books. `summons.test.mjs` checks that every summoning spell finds its creatures, and that no creature is without its numbers. `features.test.mjs` has the features that change how a class plays, and checks that everything that costs points finds them. `subclasses.test.mjs` has subclasses, feats and maneuvers. `layout.test.mjs` moves cards and tabs. `levels.test.mjs` goes up and down in levels and classes. `rules.test.mjs` checks the rules themselves. `classes.test.mjs` builds every class and subclass at every level. |

## Good to know

- **Faleria rules:** point buy (27) or the standard array, then +2/+1 or +1/+1/+1 on any stats. The ability bonuses of races and backgrounds and the origin feats of 2024 backgrounds are left out on purpose. A level 0 Aspiration gives its hit points, proficiencies and features only until level 1, and then a feat.
- Rules warn, they never block: the table decides.
- **Equipment:** an item that is worn has `isWorn` and a `slot`. The books don't say where a wondrous item goes, so `slots.js` reads it from the name; the player can set it ("Worn on", `item.place`). Only what is worn counts, and if it needs attunement, only once attuned. Weapons that are held or at the ready are attacks; a light one in the off hand attacks with a bonus action.
- **Levels** are the rows of `character.levels`, in the order they were taken; the first class gives the most. Taking a level back keeps what was picked for it.
- **Optional features** of Tasha's Cauldron are a choice of the class or subclass ("Optional features"). Those that replace another one do so once picked: `replacedBy` in `choices.js` reads it from the text.
- **Costs:** a feature can spend its own uses, a pool (`cost`), a spell slot (`cost: {slot}`), or something else once its uses are gone (`again`). `canUse` and `applyFeature` in `play.js` know them all.
- **Marked weapons:** a hex weapon, pact weapon, bonded weapon and so on are marks, picked under the feature and kept in `state.marks`. Rules then use `mark=hex` as a filter, so the bonus follows the weapon. A mark with `isAutomatic` goes to the first weapon it fits until the player picks one.
- **Infusions** at work are in `state.infused`. The item itself doesn't change: `build` adds what the infusion gives, so `sheet.items` can differ from `character.items`. Change the latter (`findOwn` in `sheet/items.js`).
- **Spell points:** a class casts with slots or points, the choice "Cast spells with" (`way`). Sorcerers have points unless the player picks slots, which is a Faleria rule: `points` in `classes/sorcerer.js` is the column of its table, and `given` the optional features that it always has. Other classes have the spell points of the DMG, and so does a sorcerer with another class that casts, plus a point for each sorcerer level. All points are in one pool (`POINTS_ID`), so there is no Font of Magic. One spell of each level from the 6th on per long rest: `state.slots` remembers which. Warlocks keep their pact slots.
- **Forms** (Wild Shape) are an entry of `state.summons` with `isForm` and no members: hit points stay the character's own, `build` takes armor class, speed, attacks and physical abilities from the beast, and worn items don't count.
- **Riding** is `state.riding`, the id of a mount; `state.moveBy` is walking, flying and so on. `speedsNow` in `round.js` has the speeds that count at the moment. The mount has its own full movement, and getting on or off takes half of the character's.
- **Buffs** are in `state.buffs` with how many rounds are left. "Next round" makes them shorter, a short rest is 600 rounds and a long rest 4800. Those the character cast itself end with its concentration. The bonuses of `BUFFS` are only on the character's own numbers; the rest is said in `note`.
- **Hero dice** (`state.heroDice`) are a Faleria rule: d6s that the DM gives, like inspiration, so the player sets how many there are and no rest brings them back. Any d20 roll of the character can add one, which spends it.
- **Summoned creatures** are in `state.summons`, each with all its numbers worked out for the caster at that moment. Several of one kind are one entry with `members`. Those of a spell end like buffs do. The Summons tab is only there while there are any. One that the player made or changed is kept in `character.creatures`, to bring back.
- **Mounts** are summons with `isMount`: each is an entry of its own, and it is kept when it goes, unless a spell brought it. Anything can be one; `readMounts` finds the usual ones (items of the type "Mount", what the "steed" spells bring, and creatures that say they can wear barding).
- **What creatures wear** are items of the character with the creature's id in `wearer`, so they come back when it goes. Mounts have the places barding, harness, saddle and other; companions have armor, two hands and other (folded until used). `sheet.items` and `sheet.equipment` are only what the character has on it; `sheet.gear[id]` is a creature's: its places, armor class, speed, attacks with held weapons and load. The functions of `slots.js` take the `wearer`, or null for the character.
- Which creatures a spell brings is read from its text (`creaturesIn`): the ones it links to, and its links to a list, such as "beasts of challenge rating 1/4". Kinds of creatures come from the manual of the spell's edition (`manualFor`) and the books that the site shows. In a book of ours, use `{@creature}` or `{@filter}` in the text and it works by itself.
- **Arranging:** `TABS` in `model/layout.js` is how the sheet is without changes. `character.layout` only has what the player changed, and a tab whose cards were moved also remembers the usual cards that were taken away (`without`), so a card that is added to `TABS` later shows up for everyone. To add a card: write it, put it in `CARDS`, and put its id in `TABS`. A phone has an order of its own (`phone`), set as `--order` on each card.
- **Looks:** `paint(el, color)` gives an element the class `has-color`, which replaces `--accent` for everything in it. So use `--accent` for what should follow the color of the sheet or card. Only the names of colors and icons are stored, and `ownGlyph` only shows those that can be picked.
- **Own cards** are in `character.cards`: a text, counters, or favorites (`pins`: attacks, features, spells and items by their id, which are drawn with the same rows as elsewhere). Counters with a maximum are in `sheet.resources`, so rests bring them back like the uses of a feature.
- **Changing features:** for those of the books, `character.changes[id]` goes over the original, and its `bonuses` come on top. A copy ("Duplicate") is one of `character.own`: it has the text, uses and dice, but not what the original always gives, so that no number counts twice.
- **Folding:** the title of a card folds it (`view.folded["card/<id>"]`). A column where everything is folded gets narrow: `cards.js` sets `--columns`, and the usual widths of a tab are `--column-1` and so on in `style.css`.
- **Combat** is `state.combat`, or null. It starts by itself with the first thing used on the Round tab, and ends with "Reset" or a rest.
- Refs are "Name|SOURCE", and subclasses go by their short name. An entry that is hidden or gone still opens the character, with a note in `sheet.missing`.
- Everything is drawn again after a change (`redraw` in `view.js`). Give what can have the focus a `data-key`, and keep what the page must remember in `session.ui`.
- **A character file can come from someone else.** Texts only reach the page through `toText`, which removes everything that could run. Never put text from a character in `innerHTML`.
- What was hidden or changed by the player keeps the feature's id (`changes`), and stays findable at the end of the Features tab.
- Items are found among what the site shows. The checkbox in `browse.js` also finds those of books that are switched off in `faleria-config.json`, such as the DMG'14.
- The page has `<base href="../">`, as the site's code looks for its data from the root: `<a href="#...">` doesn't work, set `location.hash`.
- A change should show within 0.1 seconds, also with all spells listed. Check at full, half and phone width, light and dark.

## Planned

Offline use and installing; a link in the site's Player menu. Later: an encounter tracker that uses `books.js`, `build` and the creatures of `model/summons.js`.
