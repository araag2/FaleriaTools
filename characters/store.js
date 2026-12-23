import {readCharacter} from "./model/character.js";

/**
 * Where characters are kept: in the browser, on this device. Nothing else saves or loads them, so saving online would only change this file.
 * A record is {character, title, changed, exported}: the title is for the list, which shows before the books are loaded.
 */

const SAVE_DELAY = 300;

export class Store {
	#db = globalThis.localforage.createInstance({name: "faleria-characters"});
	#waiting = null;
	#timer = null;

	constructor () {
		// Phones close pages without asking
		document.addEventListener("visibilitychange", () => { if (document.hidden) this.pSaveNow(); });
		addEventListener("pagehide", () => this.pSaveNow());
	}

	/** All records, the one that was used last first. */
	async pList () {
		await this.pSaveNow();
		const out = [];
		await this.#db.iterate(it => { out.push(it); });
		return out.sort((a, b) => b.changed - a.changed);
	}

	pGet (id) { return this.#db.getItem(id); }

	async pLoad (id) {
		const record = await this.pGet(id);
		return record && readCharacter(record.character);
	}

	/** Save soon: several changes in a row are saved together. */
	save (character, title) {
		this.#waiting = {character, title};
		clearTimeout(this.#timer);
		this.#timer = setTimeout(() => this.pSaveNow(), SAVE_DELAY);
	}

	async pSaveNow () {
		if (!this.#waiting) return;
		const {character, title} = this.#waiting;
		this.#waiting = null;
		const known = await this.pGet(character.id);
		if (!known) navigator.storage?.persist?.(); // so that the browser doesn't clear it when it needs room
		await this.pPut({...known, character, title, changed: Date.now()});
	}

	pPut (record) { return this.#db.setItem(record.character.id, record); }

	pDelete (id) { return this.#db.removeItem(id); }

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
