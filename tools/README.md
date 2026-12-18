# FaleriaTools applets

Two small desktop apps for managing the site's content. They need [Python 3](https://www.python.org/downloads/) (the python.org installer includes everything they use). Double-click the `.bat` file to open each one.

| App | Open with | What it does |
|---|---|---|
| **Source Manager** | `faleria-manager.bat` | Turn official books on or off for the whole site. Create, edit and delete your own books, and tag them "Faleria". |
| **Content Editor** | `faleria-content.bat` | Browse any book, your own or official. Add, import, edit, duplicate or delete content in your books. Hide any part of any book on the site. |

Both apps only change files in this folder (`faleria-config.json` and `homebrew/`). **The live site only changes after you publish** (see below).

## Source Manager

- **Sources tab:** double-click a row to turn a book on or off, then click **Save**. Turned-off books are hidden for everyone.
  - **Disable all official** turns off every official book and adventure, so only your own books are left. This is handy for testing.
  - **Enable all** undoes it.
- **Custom books tab:** create a book with a name and a short ID (for example `FalBG`). Tick **Tag as Faleria** to give it its own "Faleria" button in the site's filters. Pick a **Color** so the book stands out on the site.
- **Colors:** every book has a color, shown on the site in lists, search and the source filters (where each source button now starts with a colored dot). In the Sources tab, select one or more books and click **Color...** to change it, or **Default color** to undo. Click **Save**. Official books keep the site's colors unless you change them (marked `*`). Books without a color show in the plain text color.

## Content Editor

The editor has two tabs: **My books** for your own books, and **Official books** for everything that comes with the site.

### My books

1. Pick a book at the top.
2. **+ New** creates an entry of the chosen type. **Import...** takes JSON pasted in or loaded from a `.json` file: one entry, a list of entries, or a whole homebrew file, such as one saved from the site's homebrew builder.
3. Fill in the form, then click **Save entry** (or press Ctrl+S). Each save is written straight to the book's file.
4. Every entry has a **JSON** tab for anything the form doesn't cover. Fields the form can't show are marked `(custom, see JSON)` and are never lost.

**Subraces** (the site calls races "Mortal Types"): pick **+ New → Subrace**, give it a name, and choose its **Race** from the list: one of your own races or an official one, such as the Player's Handbook Elf. On the site a subrace appears as "Race (Subrace)", for example "Elf (Moon)". It gets everything from its race, so only list what it adds. If you rename one of your races, its subraces are updated to match.

**Classes and subclasses:** **+ New → Class** has a **Class** tab (hit die, saving throws, proficiencies, spellcasting, subclass title) and a **Features** tab. Give each feature a level, a name and its text. Tick ★ on the feature at each level where players pick their subclass or get its next feature. **+ New → Subclass** asks for the class: one of yours or an official one, such as the Fighter. It shows the levels at which that class gets subclass features, and only features at those levels appear on the site. Spell slot tables, starting equipment and multiclassing go in the JSON tab. If you rename one of your classes, its subclasses follow.

**Creatures:** the **Creature** tab has the token (the round picture next to the stat block: **From a file...** or **Web link...**), the CR (with an optional CR in its lair), environment, armor class, hit points and speeds. For summons and companions whose stats scale with you, such as a Wildfire Spirit, set the CR to **None** and write the hit points in **or special** (for example `5 + five times your druid level`). A speed can carry a note: `30 (hover)`. For resistance to non-magical weapons, tick the box under **Resistances** instead of typing it. For environments, tick the terrains and list any planes, such as `feywild, abyss`.

**Creatures based on another:** **+ New → Creature based on another...** starts from any creature, yours or official, for example a Riding Warhorse from the Warhorse. The form shows its whole stat block. Change only what is different (rename it, add a Kick, remove a trait, faster speed) and save. Only your changes are stored, so later changes to the original show up in the new creature too. The list shows "based on ..." next to it, and the JSON tab shows what is stored. If you rename the original, creatures based on it follow; deleting it warns you first, because they would stop working. A few official creatures use changes the editor can't show (spell lists, scaling templates): those open in the JSON tab.

**Reusing traits and actions:** in a creature's **Traits & actions** tab, **Insert from another creature...** lists every trait, action, bonus action, reaction and legendary action of every creature, yours and official. Type to search by name or creature (`bite`, `pack tactics wolf`), pick one or several, and they are copied into the section you are on, where you can change them. To keep a library of your own abilities, make a creature such as "Ability Library" in one of your books, put them on it, and hide it on the site. The copies are independent: changing the original later does not change creatures you copied it into.

**Item properties:** **+ New → Item property** makes your own weapon property, like Finesse or Versatile: a name, a short abbreviation and what it does. Open a weapon and tick it under **Your properties**. On the site it is listed with the weapon's other properties, with its description below.

**+1, +2 and +3 versions:** when an item of yours is open, tick **+1**, **+2** or **+3** next to **Also create** and save. Each one becomes an item of its own in the same book, such as "+1 Flail". On a +1 item you can add +2 and +3.
- **Bonus:** weapons and ammunition get it to attack and damage, armor and shields to AC, and everything else to spell attacks and spell save DC. A sentence saying so is added to the text; if the text already says "+1 bonus to attack rolls...", that number is raised instead.
- **Rarity:** one step up per +1, counted from the original (a mundane item counts as common, so its +1 is uncommon), up to legendary. Artifacts keep theirs.
- **Price:** left empty.
- **Later changes:** when you change the original, saving asks whether to update its versions too. **Yes** rewrites them, so changes you made to them by hand are lost; **No** leaves them as they are.

**Info & images:** every entry has an **Info & images** tab. The text there appears in the entry's **Info** tab on the site (lore, appearance, history), and the pictures in its **Images** tab. **Add from a file...** copies a picture into `homebrew/images/`; commit that folder too when you publish. **Add a web link...** uses a picture that is already online.

Text boxes use a simple format. Leave a blank line between paragraphs. Start a line with `- ` for a bullet or `## ` for a heading. A line like `![caption](homebrew/images/map.png)` shows a picture. The **Insert** menu adds pictures (from a file or a web link), dice rolls, attacks and links, for example `{@damage 2d6}` or `{@spell fireball}`.

### Official books

The official files are never changed. You can do two things with them:

- **Change an entry:** open it, edit it in the form, then click **Save as my version...**. Pick one of your books. Your version is saved there, opens in **My books**, and the original is hidden, so the site doesn't list both. This works for subclasses too: their features are copied with them. Official classes can be hidden but not copied, because their subclasses and tables all point to the original. Create your own class instead.
- **Hide parts of a book** (see below).

### Hiding content on the site

Hiding works the same way in both tabs:

| To hide... | Do this |
|---|---|
| A whole book | Untick **Show this book on the site** at the top. This is the same setting as in the Source Manager. |
| A section of a book, e.g. all of Xanathar's spells | Click the section's heading in the list (**Spells**), then **Hide all on the site**. |
| One entry | **Double-click** it in the list, or select it and press **Space**. You can also untick **Shown on the site** in its header. |
| Several entries | Select them with Ctrl+click or Shift+click, then press **Space**, right-click, or click **Hide these on the site**. |
| Everything matching a filter, e.g. all 9th-level spells | Set the filters (see below), click the heading, then **Hide these on the site**. |

The filters sit under the search box:
- **Type** (Spells, Items, ...) and **status** (shown only / hidden only).
- Once you pick a type, extra filters appear for it:
  - **Spells:** level, school, class
  - **Items:** rarity, kind, attunement
  - **Creatures:** CR, creature type, size
  - **Deities:** pantheon
  - **Subclasses:** class
- **Clear** resets all the filters.
- While filters are on, a heading stands for only the entries listed under it.

Hidden entries are greyed out in the list. Double-clicking or pressing Space again, or **Show**, undoes any of these.

- Hiding a class, subclass or race also hides its features or subraces.
- Hidden content stays in the files, but disappears from every page of the site: lists, search, filters and links.
- Each change is saved to `faleria-config.json` straight away.

## Check your changes locally (optional)

From the repository folder, run:

```bash
npm ci --ignore-scripts --engine-strict=false   # first time only
volta run --node 24 node node_modules/http-server/bin/http-server -c-1 --port 5050
```

Then open http://localhost:5050, and press Ctrl+F5 to reload if you don't see your changes. Without Volta, run the same `node ...` command with Node 24 or newer.

## Publish to the live site

The site (https://araag2.github.io/FaleriaTools/) is served straight from the `main` branch on GitHub. There is no build step, so to publish you commit the changed files and push.

**With GitHub Desktop or VS Code:** commit the changed files with a short message, then click **Push**.

**With the command line:**

```bash
git add faleria-config.json homebrew   # homebrew/ includes homebrew/images/
git commit -m "Add Faleria spells"
git push origin main
```

GitHub takes about a minute to update the site. Check progress in the repository's **Actions** tab ("pages build and deployment"). Then reload the site with Ctrl+F5.

Before pushing, remember:
- The repository is **public**. Never commit passwords, keys or private information.
- Only `faleria-config.json` and `homebrew/` (with your pictures in `homebrew/images/`) should change when you edit content. If other files show up as changed and you didn't mean to change them, leave them out of the commit.

## Tests

```bash
python tools/test_faleria_tools.py
```

This checks that every official spell, item and creature opens in the forms and saves back unchanged. It also tests the forms, import, hiding content, both tabs of the editor and the Source Manager's Disable/Enable all, all against temporary copies of the files.
