import {HERO_DIE, spendHeroDie} from "./model/play.js";
import {addResult, isInRound} from "./model/round.js";
import {build} from "./model/build.js";
import {rollDice} from "./model/dice.js";
import {toast} from "../tools/shared/dom.js";

const MAX_UNDO = 50;

/**
 * The file that is open, such as a character. Everything changes through `change`: it works out what follows from the file, saves, and tells the page.
 * `ui` is what the page has to remember while it is drawn again, such as what is typed in a search. It isn't saved.
 * Each kind of file has its own class, with `work(file)`: what is shown, such as the sheet. It has a `title` for the list of files.
 */
export class Session {
	ui = {};
	#before = [];
	#typingIn = null;

	/** `more` is what else `work` needs, such as `books`. */
	constructor (file, {store, onChange = () => {}, ...more}) {
		Object.assign(this, {file, store, onChange, ...more});
		this.refresh();
	}

	/** Work out everything again, for example once more of the books is loaded. */
	refresh () { this.result = this.work(this.file); }

	/** `key` names the input that is typed in: that counts as one change, and only parts of the page that don't hold it are drawn again. */
	change (fn, {key = null} = {}) {
		if (!key || key !== this.#typingIn) this.#before.push(structuredClone(this.file));
		if (this.#before.length > MAX_UNDO) this.#before.shift();
		this.#typingIn = key;
		fn(this.file);
		this.#update({isTyping: !!key});
	}

	/** Add to the last change, such as what the dice said: undo takes back both together. */
	amend (fn) {
		fn(this.file);
		this.#update({isTyping: false});
	}

	/** Tells the last change from others: it is another one after each change, and after undo. */
	get mark () { return this.#before.at(-1) ?? null; }

	/** Do the last change again, in another way. */
	changeAgain (fn) {
		this.file = this.restore(structuredClone(this.mark));
		this.amend(fn);
	}

	/** The file from before a change, with what undo leaves as it is. */
	restore (before) { return {...before, view: this.file.view}; }

	/** Draw the page again, after a change of `ui`. */
	show () { this.onChange({isTyping: false}); }

	/** Change how the user looks at it, such as which tab is open: `fn(view)`. Undo leaves it as it is. */
	look (fn) {
		fn(this.file.view);
		this.#update({isTyping: false});
	}

	get canUndo () { return !!this.#before.length; }

	undo () {
		if (!this.canUndo) return;
		this.file = this.restore(this.#before.pop());
		this.#typingIn = null;
		this.#update({isTyping: false});
	}

	/** Say what was done, with a way back. */
	offerUndo (text, ...actions) { toast(text, ["Undo", () => this.undo()], ...actions); }

	#update (how) {
		this.refresh();
		this.store.save(this.file, this.result.title);
		this.onChange(how);
	}

	/* ----- For rolls.js ----- */

	/** Whether the user has real dice, and only wants to see the numbers. */
	get isRollOff () { return !!this.file.view.isRollOff; }
	/** How many hero dice can be added to a roll. */
	get heroDice () { return 0; }
	/** Keep what the dice said about something, if there is a place for it. */
	record () {}
}

/** The character that is open, with its sheet. */
export class CharacterSession extends Session {
	work (character) { return build(character, this.books); }
	get character () { return this.file; }
	get sheet () { return this.result; }

	/** Open a tab of the sheet. */
	openTab (id) { this.look(view => { view.tab = id; }); }

	/** Store what is picked for a choice. */
	pick (id, values) {
		this.change(({picks}) => {
			if (values.length) picks[id] = values;
			else delete picks[id];
		});
	}

	get heroDice () { return this.character.state.heroDice; }
	/** Spend a hero die: gives what it rolled. */
	rollHeroDie () {
		this.change(spendHeroDie);
		return rollDice(HERO_DIE);
	}

	/** In combat, the log has the result of what was used. */
	record (name, result) {
		if (isInRound(this.character, name)) this.amend(it => addResult(it, name, result));
	}
}
