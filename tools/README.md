# Faleria Editor

One app for everything in Faleria's books: write spells, items, creatures, classes and races, and choose what the site shows.

**To start it, double-click `faleria-editor.bat`** in this folder. The first time, it may offer to install Python, a free program it needs: press **Y**. The editor opens in its own window and works without internet, except for official pictures.

`faleria-content.bat` and `faleria-manager.bat` still work. They open the same app, the second one on the **Sources** tab.

What you save goes into the files of this folder. **The live site only changes after you publish** (see [below](#publish-to-the-live-site)).

## Finding things

- **The name at the top left** says where you are looking: one of your books, an official book, or **All books**. Click it to switch.
- **Search** finds names. In All books you can add a book's short name, such as `fireball phb`.
- **The filter button** next to it narrows the list down: by type, by what suits that type (a spell's level, a creature's CR), and by shown or hidden.
- **On the right** you see the entry as the site will show it, updated while you type.

## Making and changing entries

| To... | Do this |
|---|---|
| Make something new | **New**, then choose what. Less common types are under **Something else**. |
| Save | **Save**, or Ctrl+S. |
| Change an official entry | Open it, edit it, then **Save to my book...** puts your version in one of your books. By default it also hides the original, so the site doesn't list both. |
| Copy an entry to another book | Point at it in the list and click the copy button. |
| Take one part from another entry | Click **…** at a section, such as Combat or Actions, and pick where to copy it from. |
| Bring in entries made elsewhere | **New → Import...**, then paste them or choose a file. |
| Duplicate, delete, or undo all changes | The **…** next to **Save**. |

Dropdowns take your own values too: type anything that isn't in the list. If the form can't show something, it says so and keeps it as it is. You can edit that with **… → Edit as JSON**.

### Writing text

- Leave an empty line between paragraphs. Start a line with `- ` for a bullet, or `## ` for a heading.
- Everything below a heading belongs to it. To go on with normal text, write `---` on a line of its own, or use **Insert → End of a heading's text**.
- **Insert → Table** starts a table, such as the one of Exhaustion. Each line is a row, with `|` between the columns: `| 1 | Disadvantage on ability checks |`. The first row has the headings, and the line `Table: ...` above it the name, which you can leave out.
- Paragraphs line up on the left. For one that starts further in, put a few spaces before it, or use **Insert → Indented paragraph**.
- **Link** adds a link to any spell, creature, item or condition. You pick it from a list.
- **Insert** adds dice, attacks, damage, pictures and more.

### Good to know

- **Creatures:** under its traits and actions, **From another creature...** copies them from any creature there is. **Spell list...** makes spellcasting: pick spells, and set how often each one can be cast.
- **Creatures based on another:** when you copy a creature, you can keep it based on the original. Only your changes are stored, and later changes to the original show up in yours too.
- **Weapons:** **Ammunition** says what a ranged weapon shoots: pick arrows, bolts and so on, an item of yours, or type a new kind. With **Or, by choice of the player**, a weapon deals one of several types of damage. The character app then asks which one after a roll.
- **Armor:** the **Category** is woven, mail, plated, or a new one that you type. It stands next to light, medium and heavy, which still decide how the armor works. Proficiencies can be with either. **Dexterity modifier** says whether it is added to the armor class. New light armor starts at "Not added".
- **Tools** are for crafting, harvesting or an activity: set the **Category** of your own ones. Races, classes, feats and backgrounds can then give "any harvesting tool" and the like. Official tools have one too: artisan's tools and the poisoner's kit are for crafting, the herbalism kit is for harvesting, and all others are for activities.
- **Weapons, tools, languages, conditions and senses that you make** show up by themselves wherever they can be given to a race, class, feat, background or creature. Make a sense under **New → Something else → Sense**.
- **Ability scores of a race:** next to +2/+1 or +1/+1/+1, **Or instead of those, players can give** allows something like +3 to one of the stats that you tick. Subraces can have it too.
- **What players can pick:** "choose 1 of these 4", from any mix of skills, tools, languages, weapons, armor and words of your own. It can give proficiency or expertise.
- **Spells it gives** (races, subraces, classes, subclasses, feats): pick the spells, the level from which a character has them, and how often each can be cast. For a kind of elf or tiefling with its own spells, make a subrace. Its spells take the place of its race's.
- The site shows only part of this by itself. Describe picks, senses and spells in the text too, so that readers find them.
- **Aspirations:** **Levels up to** names the classes a character can take at level 1. Leave it empty for any class.
- **Items:** **Stronger versions** adds a +1, +2 or +3 version as an item of its own. When you change the original, the editor asks whether to update them.
- **Weight:** type it in lb or in kg, and the other box follows. The books store pounds, and everyone can switch what the site and the character app show. 1 lb counts as 0.45 kg.
- **Distances:** write them in feet, such as "30 feet" or "30 ft.". Everyone can switch between feet, meters and both, in the menu of the site, in the character app, and above the preview. 5 feet count as 1.5 m.
- **Conditions:** make your own under **New → Something else → Condition**. You can then pick it wherever there is a list of conditions, and link to it. Players and the DM find it in the character app too.
- **Item properties:** make your own under **New → Something else → Item property**, then pick it on a weapon.
- **Classes and subclasses** are edited together with their features. Mark the levels at which players get something from their subclass.
- **Names:** when you rename something, everything in your books that belongs to it or is based on it follows.
- **Lore and pictures**, at the end of every form, fill the Info and Images tabs on the site.

## Hiding things on the site

Hidden things stay in the files, but the site no longer lists or finds them. Everything here can be undone, right away with **Undo** or later in the same place.

| To hide... | Do this |
|---|---|
| One entry | Point at it in the list and click the eye. |
| Everything of a type in a book | Point at the heading, such as Spells, then **… → Hide all**. |
| Everything that matches a search or filter | The same: the menu then says **Hide these**. |
| A whole book | The **…** next to the book's name, or its switch in **Sources**. |

Hiding a class or race hides its features or subraces too.

## Sources

The **Sources** tab lists every book, yours and official:

- **Switch:** whether the site shows the book. **Show all** and **Hide all** do it for a whole group, and the **…** at the top for every book.
- **Color:** the color of the book's name on the site. Click it to change it.
- **Star** (your books): puts it in the "Faleria" group of the site's source filter.
- **New book:** needs a name and a short ID. The ID can't change later.
- **…** (your books): change the details, or delete the book.

Changes here are saved right away.

## Publish to the live site

The site (https://araag2.github.io/FaleriaTools/) shows what is on the `main` branch on GitHub.

**With GitHub Desktop or VS Code:** commit the changed files with a short message, then click **Push**.

**With the command line:**

```bash
git add faleria-config.json homebrew
git commit -m "Add Faleria spells"
git push origin main
```

GitHub takes about a minute to update the site. Then reload it with Ctrl+F5.

- The repository is **public**. Never publish passwords, keys or private information.
- Editing only changes `faleria-config.json` and the `homebrew` folder, which includes your pictures. If other files show up as changed, leave them out.

## If something goes wrong

- **"The file has changed":** something else changed the book while you had it open, such as a `git pull`. Nothing is overwritten. Let the editor read it again: what you typed stays, and you can save once more.
- **Nothing opens:** double-click the `.bat` file inside this folder. A copy of only that file elsewhere doesn't work; a shortcut to it does.

For how the editor is built and how to add to it, see [CLAUDE.md](CLAUDE.md).
