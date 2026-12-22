import {Form, FormError, clone, isSame, keysOf} from "./fields.js";

/** The entry being edited, as a form or as JSON. An official one can be edited too, but only saved as a copy in a custom book. */
export class Entry {
	/** @param row Where the entry is, see database.js */
	constructor (database, {type, book, index, ent}) {
		Object.assign(this, {database, type, book, index, isJson: false, form: null, problem: ""});
		this.saved = ent;
	}

	static async pOpen (database, row) {
		// What the site shows of an official entry is spread over several files, so its full self is what counts as saved
		const entry = new Entry(database, row.book ? row : {...row, ent: await database.pGetFull(row)});
		await entry.pLoad();
		return entry;
	}

	/** Show an entry in the form: `stored` is how it is kept in the file, which for a copy is only what differs from its base. */
	async pLoad (stored = this.saved) {
		this.stored = stored;
		this.problem = "";
		this.json = JSON.stringify(stored, null, "\t");
		if (!this.type.fields.length) this.isJson = true;
		else {
			try {
				this.form = new Form(this.type.fields, await this.database.pResolve(this.type.prop, stored));
			} catch (e) {
				if (!(e instanceof FormError)) throw e;
				[this.problem, this.isJson, this.form] = [e.message, true, null];
			}
		}
	}

	_parseJson () {
		try {
			const ent = JSON.parse(this.json);
			if (typeof ent !== "object" || !ent || Array.isArray(ent)) throw new Error("it must be a single { ... } object");
			return ent;
		} catch (e) {
			throw new FormError(`The JSON isn't valid: ${e.message}.`);
		}
	}

	/** The entry to store. */
	async pGetStored () {
		if (this.isJson) return this._parseJson();
		const full = this.form.dump();
		return this.stored._copy ? this.database.pMakeCopy(this.type.prop, full, this.stored) : full;
	}

	/** The entry as the site shows it. */
	async pGetFull () {
		return this.isJson ? this.database.pResolve(this.type.prop, this._parseJson()) : this.form.dump();
	}

	/**
	 * Save it with `pStore(ent)`, which gives the entry as it is stored now: with the references of a class, for example. Or null, if the user cancels.
	 * What is typed in the meantime still counts as a change.
	 */
	async pSave (pStore) {
		const {json, form} = this;
		const values = clone(form?.values);
		const saved = await pStore(await this.pGetStored());
		if (!saved) return null;
		this.saved = saved;
		this.stored = saved;
		if (this.json === json) this.json = JSON.stringify(saved, null, "\t");
		if (!this.isJson) form.rebase(await this.database.pResolve(this.type.prop, saved), values);
		return saved;
	}

	async pIsChanged () {
		try {
			return !isSame(await this.pGetStored(), this.saved);
		} catch (e) {
			return true;
		}
	}

	async pSwitchJson () {
		const ent = await this.pGetStored();
		const wasJson = this.isJson;
		this.isJson = !wasJson;
		await this.pLoad(ent);
		if (wasJson && this.isJson) throw new FormError(this.problem || "This type has no form yet.");
	}

	/** Take what a section of the form holds from another full entry (never its name). Gives a function that undoes it. */
	takeSection (section, other) {
		const before = this.form;
		const ent = before.dumpWith(section.fields.filter(it => it.id !== "name"), other);
		this.form = new Form(this.type.fields, ent);
		return () => { this.form = before; };
	}

	/** Undo the changes in a section, including its name. */
	async pResetSection (section) {
		const saved = await this.database.pResolve(this.type.prop, this.saved);
		const values = new Form(section.fields, saved).values;
		const ent = {...this.form.orig};
		for (const k of keysOf(section.fields)) {
			if (k in saved) ent[k] = saved[k];
			else delete ent[k];
		}
		this.form = Object.assign(new Form(this.type.fields, ent), {values: {...this.form.values, ...values}});
	}
}
