import {ChangedOnDiskError} from "./store.js";
import {clone, isSame} from "./fields.js";

/**
 * A settings file that is changed in small steps. Each step starts from what is on disk, so changes from elsewhere (a `git pull`,
 * an edit by hand) are kept. Steps that come quickly after each other wait for their turn.
 */
export class SharedFile {
	constructor (path, store) {
		Object.assign(this, {path, data: {}, version: null, _store: store, _last: Promise.resolve()});
	}

	async pLoad () {
		Object.assign(this, await this._store.pLoad(this.path));
	}

	/** `change` edits a copy of the data, which only counts once it is saved. */
	pUpdate (change) {
		const pRun = () => this._pUpdate(change);
		return this._last = this._last.then(pRun, pRun);
	}

	async _pUpdate (change, isRetry = false) {
		const data = clone(this.data);
		change(data);
		if (isSame(data, this.data)) return;
		try {
			this.version = await this._store.pSave(this.path, data, this.version);
		} catch (e) {
			if (isRetry || !(e instanceof ChangedOnDiskError)) throw e;
			await this.pLoad();
			return this._pUpdate(change, true);
		}
		this.data = data;
	}
}
