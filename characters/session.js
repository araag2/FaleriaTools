import {build} from "./model/build.js";

const MAX_UNDO = 50;

/**
 * The character that is open. Everything changes through `change`: it works out the sheet again, saves, and tells the page.
 * `ui` is what the page has to remember while it is drawn again, such as what is typed in a search. It isn't saved.
 */
export class Session {
	ui = {};
	#before = [];
	#typingIn = null;

	constructor (character, {books, store, onChange}) {
		Object.assign(this, {character, books, store, onChange});
		this.refresh();
	}

	/** Work out the sheet again, for example once more of the books is loaded. */
	refresh () { this.sheet = build(this.character, this.books); }

	/** `key` names the input that is typed in: that counts as one change, and only parts of the page that don't hold it are drawn again. */
	change (fn, {key = null} = {}) {
		if (!key || key !== this.#typingIn) this.#before.push(structuredClone(this.character));
		if (this.#before.length > MAX_UNDO) this.#before.shift();
		this.#typingIn = key;
		fn(this.character);
		this.#update({isTyping: !!key});
	}

	/** Add to the last change, such as what the dice said: undo takes back both together. */
	amend (fn) {
		fn(this.character);
		this.#update({isTyping: false});
	}

	/** Change how the player looks at the sheet, such as which tab is open: `fn(view)`. Undo leaves it as it is. */
	look (fn) {
		fn(this.character.view);
		this.#update({isTyping: false});
	}

	get canUndo () { return !!this.#before.length; }

	undo () {
		if (!this.canUndo) return;
		this.character = {...this.#before.pop(), view: this.character.view};
		this.#typingIn = null;
		this.#update({isTyping: false});
	}

	#update (how) {
		this.refresh();
		this.store.save(this.character, this.sheet.title);
		this.onChange(how);
	}

	/** Store what is picked for a choice. */
	pick (id, values) {
		this.change(({picks}) => {
			if (values.length) picks[id] = values;
			else delete picks[id];
		});
	}
}
