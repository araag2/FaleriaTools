import {readCharacter} from "./model/character.js";

/**
 * Where characters are kept: in the browser, on this device. Nothing else saves or loads them, so saving online would only change this file.
 * A record is {character, title, changed, exported}: the title is for the list, which shows before the books are loaded.
 */

const SAVE_DELAY = 300;
/** Where the last change waits if the page closes before the database has it. */
const UNSAVED = "faleria-characters-unsaved";

export class Store {
	#db = globalThis.localforage.createInstance({name: "faleria-characters"});
	#waiting = null;
	#timer = null;
	/** The last change, until the database has it. */
	#unsaved = null;
	/** The record that was read or written last, so that saving can start at once when the page closes. */
	#last = null;

	constructor () {
		// Phones close pages without asking, and the database may be too slow for a page that closes
		const saveLast = () => {
			if (!this.#unsaved) return;
			try { localStorage.setItem(UNSAVED, JSON.stringify({...this.#unsaved, changed: Date.now()})); } catch { /* there is no room for it */ }
			this.pSaveNow();
		};
		document.addEventListener("visibilitychange", () => { if (document.hidden) saveLast(); });
		addEventListener("pagehide", saveLast);
		this.#pRecovered = this.#pRecover();
	}

	#pRecovered;
	/** Save what the page couldn't when it was closed. */
	async #pRecover () {
		const unsaved = JSON.parse(localStorage.getItem(UNSAVED));
		if (!unsaved) return;
		const known = await this.#db.getItem(unsaved.character.id);
		if (!(known?.changed >= unsaved.changed)) await this.pPut({exported: null, ...known, ...unsaved});
		localStorage.removeItem(UNSAVED);
	}

	/** All records, the one that was used last first. */
	async pList () {
		await this.#pRecovered;
		await this.pSaveNow();
		const out = [];
		await this.#db.iterate(it => { out.push(it); });
		return out.sort((a, b) => b.changed - a.changed);
	}

	async pGet (id) {
		await this.#pRecovered;
		return this.#last?.character.id === id ? this.#last : this.#last = await this.#db.getItem(id);
	}

	async pLoad (id) {
		const record = await this.pGet(id);
		return record && readCharacter(record.character);
	}

	/** Save now, and what changes shortly after that together. */
	save (character, title) {
		this.#waiting = this.#unsaved = {character, title};
		if (this.#timer) return;
		this.pSaveNow();
		this.#timer = setTimeout(() => { this.#timer = null; this.pSaveNow(); }, SAVE_DELAY);
	}

	async pSaveNow () {
		if (!this.#waiting) return;
		const saving = this.#waiting;
		const {character, title} = saving;
		this.#waiting = null;
		const known = this.#last?.character.id === character.id ? this.#last : await this.pGet(character.id);
		if (!known) navigator.storage?.persist?.(); // so that the browser doesn't clear it when it needs room
		await this.pPut({...known, character, title, changed: Date.now()});
		if (this.#unsaved !== saving) return;
		this.#unsaved = null;
		localStorage.removeItem(UNSAVED);
	}

	pPut (record) {
		this.#last = record;
		return this.#db.setItem(record.character.id, record);
	}

	pDelete (id) {
		this.#last = null;
		return this.#db.removeItem(id);
	}

	/** Give the character as a file. */
	async pExport (id) {
		await this.pSaveNow();
		const record = await this.pGet(id);
		const link = document.createElement("a");
		link.href = URL.createObjectURL(new Blob([JSON.stringify(record.character, null, "\t")], {type: "application/json"}));
		link.download = `${record.character.name.replace(/[^\p{L}\p{N} _-]/gu, "").trim() || "Character"}.faleria.json`;
		link.click();
		setTimeout(() => URL.revokeObjectURL(link.href), 10000);
		await this.pPut({...record, exported: Date.now()});
	}

	/** The character in a file. Throws an error for the user if there is none. */
	async pReadFile (file) {
		let json;
		try {
			json = JSON.parse(await file.text());
		} catch {
			throw new Error("This file isn't a Faleria character.");
		}
		return readCharacter(json);
	}
}
