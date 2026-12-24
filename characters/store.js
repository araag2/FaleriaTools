import {readEncounter} from "./model/encounter/encounter.js";
import {readParty} from "./model/encounter/party.js";
import {readCharacter} from "./model/character.js";
import {filesIn, makeBackup} from "./model/backup.js";

/**
 * Where files are kept: in the browser, on this device. Nothing else saves or loads them, so saving online would only change this file.
 * Each kind of file has a store. A record is {[kind], title, created, changed, exported}, such as {character, title, ...}: the title is for the list, which shows before the books are loaded.
 * Those from before the app kept it have no `created`.
 */

/** `read` brings a file up to date, or throws an error for the user if it is something else. */
const KINDS = {
	character: {database: "faleria-characters", read: readCharacter, extension: "faleria.json", unnamed: "Character", all: "Characters"},
	encounter: {database: "faleria-encounters", read: readEncounter, extension: "encounter.json", unnamed: "Encounter", all: "Encounters"},
	party: {database: "faleria-parties", read: readParty, extension: "party.json", unnamed: "Party", all: "Parties"},
};
const SAVE_DELAY = 300;

/** Ask the browser not to clear what is saved when it needs room. */
const askToKeep = () => navigator.storage?.persist?.();
/** Give the user a file. */
function download (name, content) {
	const link = document.createElement("a");
	link.href = URL.createObjectURL(new Blob([JSON.stringify(content, null, "\t")], {type: "application/json"}));
	link.download = name;
	link.click();
	setTimeout(() => URL.revokeObjectURL(link.href), 10000);
}

export class Store {
	#kind;
	#opts;
	#db;
	/** Where the last change waits if the page closes before the database has it. */
	#unsavedKey;
	#waiting = null;
	#timer = null;
	/** The last change, until the database has it. */
	#unsaved = null;
	/** The record that was read or written last, so that saving can start at once when the page closes. */
	#last = null;

	constructor (kind) {
		this.#kind = kind;
		this.#opts = KINDS[kind];
		this.#db = globalThis.localforage.createInstance({name: this.#opts.database});
		this.#unsavedKey = `${this.#opts.database}-unsaved`;
		// Phones close pages without asking, and the database may be too slow for a page that closes
		const saveLast = () => {
			if (!this.#unsaved) return;
			try { localStorage.setItem(this.#unsavedKey, JSON.stringify({...this.#unsaved, changed: Date.now()})); } catch { /* there is no room for it */ }
			this.pSaveNow();
		};
		document.addEventListener("visibilitychange", () => { if (document.hidden) saveLast(); });
		addEventListener("pagehide", saveLast);
		this.#pRecovered = this.#pRecover();
	}

	#idOf = record => record[this.#kind].id;

	#pRecovered;
	/** Save what the page couldn't when it was closed. */
	async #pRecover () {
		const unsaved = JSON.parse(localStorage.getItem(this.#unsavedKey));
		if (!unsaved) return;
		const known = await this.#db.getItem(this.#idOf(unsaved));
		if (!(known?.changed >= unsaved.changed)) await this.pPut({...known ?? {exported: null, created: unsaved.changed}, ...unsaved});
		localStorage.removeItem(this.#unsavedKey);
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
		return this.#last && this.#idOf(this.#last) === id ? this.#last : this.#last = await this.#db.getItem(id);
	}

	/** The file itself, brought up to date. */
	async pLoad (id) {
		const record = await this.pGet(id);
		return record && this.#opts.read(record[this.#kind]);
	}

	/** Save now, and what changes shortly after that together. */
	save (file, title) {
		this.#waiting = this.#unsaved = {[this.#kind]: file, title};
		if (this.#timer) return;
		this.pSaveNow();
		this.#timer = setTimeout(() => { this.#timer = null; this.pSaveNow(); }, SAVE_DELAY);
	}

	async pSaveNow () {
		if (!this.#waiting) return;
		const saving = this.#waiting;
		const id = this.#idOf(saving);
		this.#waiting = null;
		const known = this.#last && this.#idOf(this.#last) === id ? this.#last : await this.pGet(id);
		if (!known) askToKeep();
		await this.pPut({...known ?? {created: Date.now()}, ...saving, changed: Date.now()});
		if (this.#unsaved !== saving) return;
		this.#unsaved = null;
		localStorage.removeItem(this.#unsavedKey);
	}

	pPut (record) {
		this.#last = record;
		return this.#db.setItem(this.#idOf(record), record);
	}

	/** Put in what comes from elsewhere, such as a file. */
	async pAdd (records) {
		if (records.length) askToKeep();
		for (const it of records) await this.pPut(it);
	}

	pDelete (id) {
		this.#last = null;
		return this.#db.removeItem(id);
	}

	/** Give it as a file. */
	async pExport (id) {
		await this.pSaveNow();
		const record = await this.pGet(id);
		const file = record[this.#kind];
		download(`${file.name.replace(/[^\p{L}\p{N} _-]/gu, "").trim() || this.#opts.unnamed}.${this.#opts.extension}`, file);
		await this.pPut({...record, exported: Date.now()});
	}

	/** Give all of them as one file. */
	async pExportAll () {
		const records = await this.pList();
		const today = new Date();
		download(`${this.#opts.all} ${[today.getFullYear(), today.getMonth() + 1, today.getDate()].map(it => `${it}`.padStart(2, "0")).join("-")}.${this.#opts.extension}`, makeBackup(this.#kind, records.map(it => it[this.#kind])));
		for (const it of records) await this.pPut({...it, exported: Date.now()});
	}

	/** What is in a file of the user: one, or all of a copy with several. Throws an error for the user if it is something else. */
	async pReadFiles (file) {
		const text = await file.text();
		let json = null; // which is none of them either
		try { json = JSON.parse(text); } catch { /* `read` says what is wrong */ }
		return filesIn(json, this.#kind).map(this.#opts.read);
	}
}
