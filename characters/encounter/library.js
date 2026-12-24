import {addTag, changeTag, cleanPath, findEncounters, hasTag, isInFolder, listFolders, listTags, nameOfFolder, parentOf, pathAfter, takeTag} from "../model/encounter/library.js";
import {layout, setLayout} from "./layout.js";
import {copyOf} from "../files.js";
import {pLoadEncounter} from "./session.js";
import {readEncounter} from "../model/encounter/encounter.js";
import {resetFight} from "../model/encounter/turns.js";

export const KIND = {kind: "encounter", one: "encounter", isMany: true};
export const nameOf = ({encounter}) => encounter.name || "Unnamed encounter";

/**
 * All encounters on this device, and what the DM does with them from outside: moving them to folders, giving them tags, resetting a fight.
 * Each change is saved at once, and gives a function that takes it back. `onChange` draws the page again.
 * In `ui`, the page remembers what is typed in the search, the names of the `tags` that are looked for, and the id of the one that is `selected`.
 */
export class Library {
	ui = {search: "", tags: [], selected: null};
	/** {encounter, title, changed, exported}, as in the store, brought up to date. */
	records = [];
	/** How many can't be read, as a newer version of the app saved them. */
	unread = 0;
	/** The encounters that were built for the preview, by their id: {record, table}. */
	#built = new Map();

	constructor ({stores, books, pBooks}) {
		Object.assign(this, {store: stores.encounter, stores, books, pBooks, onChange: () => {}});
	}

	/** Draw the page again, after a change of `ui` or of what is in the store. */
	show () { this.onChange({isTyping: false}); }

	async pRefresh () {
		const all = await this.store.pList();
		this.records = all.flatMap(it => {
			try { return [{...it, encounter: readEncounter(it.encounter)}]; } catch { return []; }
		});
		this.unread = all.length - this.records.length;
		this.#keepFolders();
	}

	/* ----- What there is ----- */

	get encounters () { return this.records.map(it => it.encounter); }
	get folders () { return listFolders(this.encounters, layout.folders); }
	get tags () { return listTags(this.encounters); }
	get found () { return findEncounters(this.records, {folder: layout.folder, sort: layout.sort, ...this.ui}); }
	get (id) { return this.records.find(it => it.encounter.id === id) ?? null; }

	/** Folders stay when the last encounter leaves them. */
	#keepFolders () {
		const paths = this.folders.map(it => it.path);
		if (paths.join("\n") !== layout.folders.join("\n")) setLayout({folders: paths});
		if (layout.folder === null ? !paths.length : !paths.includes(layout.folder)) setLayout({folder: ""});
	}

	/** The fighters of one for the preview, or null as long as they load. */
	tableOf (record) {
		const known = this.#built.get(record.encounter.id);
		if (known?.record !== record) this.#pBuild(record);
		return known?.table ?? null;
	}
	async #pBuild (record) {
		const {id} = record.encounter;
		this.#built.set(id, {table: this.#built.get(id)?.table ?? null, record});
		const table = (await pLoadEncounter(id, this))?.table;
		if (!table || this.#built.get(id).record !== record) return;
		const isNew = record.title !== table.title;
		record.title = table.title;
		this.#built.set(id, {table, record});
		if (isNew) await this.store.pPut(record);
		this.show();
	}

	/* ----- Changes ----- */

	async #pPut (records, {isTyping = false} = {}) {
		for (const it of records) await this.store.pPut(it);
		const ids = records.map(it => it.encounter.id);
		this.records = [...this.records.filter(it => !ids.includes(it.encounter.id)), ...records];
		this.#keepFolders();
		this.onChange({isTyping});
	}

	/** Where an encounter is and what it is called has nothing to do with when it was played, so it keeps its time. */
	async #pChange (test, fn, how) {
		const before = this.records.filter(({encounter}) => test(encounter));
		const {folders, folder} = layout;
		await this.#pPut(before.map(it => {
			const encounter = structuredClone(it.encounter);
			fn(encounter);
			return {...it, encounter};
		}), how);
		return () => {
			setLayout({folders, folder});
			return this.#pPut(before);
		};
	}
	pChange (id, fn, how) { return this.#pChange(it => it.id === id, fn, how); }

	pReset (id) { return this.pChange(id, resetFight); }
	pMove (id, folder) { return this.pChange(id, it => { it.folder = folder; }); }

	async pAdd (records) {
		await this.#pPut(records);
		this.ui.selected = records[0].encounter.id;
		this.show();
	}
	pDuplicate (id) { return this.pAdd([copyOf(this.get(id), KIND)]); }
	async pDelete (id) {
		const record = this.get(id);
		await this.store.pDelete(id);
		this.records = this.records.filter(it => it !== record);
		this.show();
		return () => this.#pPut([record]);
	}
	async pExport (id) {
		await this.store.pExport(id);
		await this.pRefresh();
		this.show();
	}

	/** Typing "Act 1/The old mine" makes both. */
	addFolder (name, parent = "") {
		const path = cleanPath(`${parent}/${name}`);
		if (path) setLayout({folders: [...layout.folders, path], folder: path});
		this.#keepFolders();
		this.show();
		return path;
	}
	/** Give a folder another path, along with all that is in it. */
	async #pChangeFolder (from, to) {
		const undo = await this.#pChange(it => isInFolder(it.folder, from), it => { it.folder = pathAfter(it.folder, from, to); });
		setLayout({folders: layout.folders.map(it => pathAfter(it, from, to)).filter(Boolean), folder: layout.folder && pathAfter(layout.folder, from, to)});
		this.#keepFolders();
		this.show();
		return undo;
	}
	pRenameFolder (path, name) { return this.#pChangeFolder(path, cleanPath(`${parentOf(path)}/${name}`)); }
	pMoveFolder (path, parent) { return this.#pChangeFolder(path, cleanPath(`${parent}/${nameOfFolder(path)}`)); }
	/** What is in it goes to the folder around it. */
	pDeleteFolder (path) { return this.#pChangeFolder(path, parentOf(path)); }

	pAddTag (id, tag) { return this.pChange(id, it => addTag(it, tag)); }
	pTakeTag (id, name) { return this.pChange(id, it => takeTag(it, name)); }
	/** For all encounters that have it. */
	pChangeTag (name, more) {
		this.ui.tags = this.ui.tags.map(it => it === name ? more.name ?? name : it);
		return this.#pChange(it => hasTag(it, name), it => changeTag(it, name, more));
	}
	pDeleteTag (name) {
		this.ui.tags = this.ui.tags.filter(it => it !== name);
		return this.#pChange(it => hasTag(it, name), it => takeTag(it, name));
	}
}
