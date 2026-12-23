import {getType} from "./types/index.js";
import {pAsk, pConfirm, toast} from "../shared/dom.js";

/** Hiding things on the site and showing them again: entries, everything of a type in a book, or whole books. */

const CORE_BOOKS = ["PHB", "MM", "DMG", "XPHB", "XMM", "XDMG"];
const EXPLAIN = "Hidden things stay in the files, but aren't in the site's lists, search and filters.";

export class Hiding {
	/** `onChange` is called after something was hidden or shown. */
	constructor (database, onChange) {
		Object.assign(this, {_database: database, _config: database.library.config, _onChange: onChange});
	}

	/** Why the site doesn't show a row's entry, see config.js. */
	why ({type, ent, source}) { return this._config.whyHidden(type, ent, source); }

	/** Make a change, and offer to undo it. */
	async _pChange (pChange, text) {
		const undo = await pChange;
		this._onChange();
		toast(text, ["Undo", async () => {
			await this._config.pChange(undo);
			this._onChange();
		}]);
	}

	_nameOf (rows) { return rows.length === 1 ? `"${rows[0].name}"` : `these ${rows.length}`; }

	_describe (rows, isHidden) { return `${rows.length === 1 ? `"${rows[0].name}" is` : `${rows.length} entries are`} ${isHidden ? "hidden" : "shown"} on the site.`; }

	/** What the site counts an entry as: a subrace is a race. */
	_categoryOf ({type, ent, source}) { return type.toHideRow(ent, source).category; }

	async _pGetHideRows (rows) { return (await Promise.all(rows.map(it => this._database.pGetHideRows(it)))).flat(); }

	/** The entries of some types in a book. Not subraces without a name: to the site those are the race itself, such as Human. */
	async _pGetSection (types, source) {
		const rows = await this._database.pGetRows(types.map(it => it.prop));
		return rows.filter(it => it.source === source && (it.ent.name || it.type.hideCategories.length));
	}

	async pSetEntries (rows, isHidden) {
		if (!isHidden) {
			const books = new Set(rows.filter(it => this.why(it) === "book").map(it => it.source));
			if (books.size) return this._pAskAboutBooks([...books]);
			const sections = Map.groupBy(rows.filter(it => this.why(it) === "section"), it => `${this._categoryOf(it)}|${it.source}`);
			if (sections.size) return this._pShowFromSections(rows, [...sections.values()]);
		}
		await this._pChange(this._config.pSetEntries(await this._pGetHideRows(rows), isHidden), this._describe(rows, isHidden));
	}

	/** Everything of some types in a book, which are listed together. */
	async pSetSection (types, source, isHidden) {
		const rows = await this._pGetHideRows(await this._pGetSection(types, source));
		await this._pChange(this._config.pSetSection(types, source, rows, isHidden), `All ${types[0].plural.toLowerCase()} of ${this._database.getSource(source).name} are ${isHidden ? "hidden" : "shown"} on the site.`);
	}

	/** Entries can't be shown while their whole book is hidden. */
	async _pAskAboutBooks (ids) {
		const names = ids.map(id => this._database.getSource(id).name);
		const isOne = ids.length === 1;
		if (await pConfirm({
			title: isOne ? "The whole book is hidden" : `${ids.length} books are hidden as a whole`,
			text: `The site doesn't show anything of ${isOne ? names[0] : `${names.slice(0, 5).join(", ")}${ids.length > 5 ? ` and ${ids.length - 5} more` : ""}`}. Show the ${isOne ? "book" : "books"} first, then you can hide parts of ${isOne ? "it" : "them"}.`,
			yes: isOne ? "Show the book" : "Show the books",
		})) await this._pChange(this._config.pSetBooks(ids, false), `${isOne ? `${names[0]} is` : `${ids.length} books are`} shown on the site.`);
	}

	/** Show entries that are hidden with everything of their type in their book: `sections` are the rows by section. */
	async _pShowFromSections (rows, sections) {
		let left = "";
		if (sections.length === 1) {
			const type = getType(this._categoryOf(sections[0][0]));
			const what = type.plural.toLowerCase();
			const answer = await pAsk({
				title: `All ${what} of this book are hidden`,
				text: `Show all of them again, or only ${this._nameOf(rows)}?`,
				buttons: [["", "Cancel"], ["all", `All ${what}`], ["these", rows.length === 1 ? "Only this one" : "Only these", "main"]],
			});
			if (!answer) return;
			if (answer === "all") return this.pSetSection([type], rows[0].source, false);
			left = ` The other ${what} stay hidden.`;
		}
		// The rest of each section is hidden one by one instead
		const own = await this._pGetHideRows(rows);
		const ownKeys = new Set(own.map(it => JSON.stringify(it)));
		const change = {remove: {disabledEntries: own}, add: {disabledEntries: []}};
		for (const [first] of sections) {
			const type = getType(this._categoryOf(first));
			const all = await this._pGetSection([type, ...(type.followers ? [getType(type.followers)] : [])], first.source);
			change.remove.disabledEntries.push(...type.hideCategories.map(category => ({category, source: first.source})));
			change.add.disabledEntries.push(...(await this._pGetHideRows(all)).filter(it => !ownKeys.has(JSON.stringify(it))));
		}
		await this._pChange(this._config.pChange(change), `${this._describe(rows, false)}${left}`);
	}

	async pSetBook (id, isHidden) {
		if (isHidden && !await this.pConfirmHide([id])) return;
		await this._pChange(this._config.pSetBooks([id], isHidden), `${this._database.getSource(id).name} is ${isHidden ? "hidden" : "shown"} on the site.`);
	}

	/** Ask before hiding books that the site can hardly do without. */
	async pConfirmHide (ids) {
		const core = ids.filter(id => CORE_BOOKS.includes(id));
		return !core.length || pConfirm({
			title: ids.length > 1 ? `Hide ${ids.length} books?` : `Hide ${this._database.getSource(ids[0]).name}?`,
			text: `${ids.length > 1 ? "The core rulebooks are among them." : "This is one of the core rulebooks."} Most of the site's classes, races, spells and items come from those. ${EXPLAIN}`,
			yes: "Hide",
		});
	}
}
