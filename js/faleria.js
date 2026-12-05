"use strict";

/**
 * FaleriaTools site configuration (not part of upstream 5etools).
 *
 * Reads `faleria-config.json` from the site root, which is edited with `tools/faleria_manager.py`:
 *   {
 *     "disabledSources": ["XGE", ...],   // sources hidden site-wide, for every visitor
 *     "faleriaSources": ["FalBG", ...],  // sources shown under the "Faleria" group in source filters
 *     "disabledEntries": [               // parts of books hidden site-wide (edited with `tools/faleria_content.py`)
 *       {"category": "spell", "source": "XGE"},                       // a whole section of a book
 *       {"category": "spell", "source": "PHB", "name": "Fireball"},   // one entry (plus any extra fields its hash needs)
 *     ]
 *   }
 *
 * Upstream code calls into this through small hooks (see `node/faleria-patch.js`), always guarded with
 * `globalThis.FaleriaUtil?.`, so the site still works if this file or the config is missing.
 */
globalThis.FaleriaUtil = class {
	static _CONFIG_PATH = "faleria-config.json";

	static _pInit = null;
	static _disabledSources = new Set();
	static _faleriaSources = new Set();
	static _disabledEntries = [];
	static _isLoaded = false;
	static _siteExcludes = null;

	/** Load the config once. Safe to call many times; never throws. */
	static pInit () {
		return (this._pInit ||= this._pInit_());
	}

	static async _pInit_ () {
		try {
			const baseUrl = globalThis.Renderer?.get?.()?.baseUrl ?? "";
			const response = await fetch(`${baseUrl}${this._CONFIG_PATH}`, {cache: "no-cache"});
			if (!response.ok) return;
			const config = await response.json();
			this._disabledSources = new Set((config.disabledSources || []).map(it => `${it}`.toLowerCase()));
			this._faleriaSources = new Set((config.faleriaSources || []).map(it => `${it}`.toLowerCase()));
			this._disabledEntries = (config.disabledEntries || []).filter(it => it?.category && it?.source);
		} catch (e) {
			// Report without breaking page load (same pattern as upstream code)
			setTimeout(() => { throw new Error(`Failed to load "${this._CONFIG_PATH}"; continuing without it. ${e.message}`); });
		} finally {
			this._isLoaded = true;
			this._siteExcludes = null;
		}
	}

	static _getSourceJson (source) {
		return `${source?.source || source || ""}`.toLowerCase();
	}

	static isFaleriaSource (source) {
		return this._faleriaSources.has(this._getSourceJson(source));
	}

	static isDisabledSource (source) {
		return this._disabledSources.has(this._getSourceJson(source));
	}

	/** Site-wide blocklist rows, in `ExcludeUtil` format. These are never saved to the user's own blocklist. */
	static getSiteExcludes () {
		if (this._siteExcludes) return this._siteExcludes;
		const out = [
			...[...this._disabledSources].map(source => ({hash: "*", category: "*", source})),
			...this._disabledEntries.flatMap(it => this._getEntryExcludes(it)),
		];
		if (this._isLoaded) this._siteExcludes = out; // cache only once the config is in
		return out;
	}

	/**
	 * A `disabledEntries` row -> a blocklist row. The hash is built the same way the site's own blocklist page builds it
	 * (`UrlUtil.URL_TO_HASH_BUILDER[category]`), so the config only stores readable fields (name, source, ...).
	 */
	static _getEntryExcludes (row) {
		const out = [this._getEntryExclude(row)];
		// A race with subraces is also listed as "Race (Base)" (`Renderer.race.mergeSubraces`): hide that too
		if (row.category === "race" && row.name && !row.name.includes("(")) out.push(this._getEntryExclude({...row, name: `${row.name} (Base)`}));
		return out.filter(Boolean);
	}

	static _getEntryExclude (row) {
		const {category, source} = row;
		if (!row.name) return {hash: "*", category, source};
		try {
			const builder = globalThis.UrlUtil?.URL_TO_HASH_BUILDER?.[category];
			const hash = builder ? builder(row) : UrlUtil.encodeForHash([row.name, source]);
			return {hash, category, source};
		} catch (e) {
			setTimeout(() => { throw new Error(`Could not hide "${row.name}" (${category}, ${source}) from "${this._CONFIG_PATH}": ${e.message}`); });
			return null;
		}
	}
};

// Start loading immediately, so the config is (almost always) ready before any filters are built
if (typeof window !== "undefined") globalThis.FaleriaUtil.pInit().then(null);
