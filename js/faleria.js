"use strict";

/**
 * FaleriaTools site configuration (not part of upstream 5etools).
 *
 * Reads `faleria-config.json` from the site root, which the Faleria Editor writes (`tools/editor/config.js`):
 *   {
 *     "disabledSources": ["XGE", ...],   // sources hidden site-wide, for every visitor
 *     "faleriaSources": ["FalBG", ...],  // sources shown under the "Faleria" group in source filters
 *     "disabledEntries": [               // parts of books hidden site-wide
 *       {"category": "spell", "source": "XGE"},                       // a whole section of a book
 *       {"category": "spell", "source": "PHB", "name": "Fireball"},   // one entry (plus any extra fields its hash needs)
 *     ],
 *     "sourceColors": {"PHB": "#4a6898"} // display colors that replace a book's default one (custom books keep
 *                                        // theirs in their own file: `_meta.sources[].color`)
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
	static _sourceColors = {};
	static _isLoaded = false;
	static _siteExcludes = null;

	static _KEY_WEIGHT_UNIT = "faleria-weight-unit"; // as in `tools/shared/weight.js`
	static _KG_PER_LB = 0.45359237;
	static _weightUnit = null;
	static _weightCells = new Map();
	static _weightFilter = null;

	static _PAGE_ASPIRATIONS = "aspirations.html";
	static _CAT_ID_ASPIRATION = 1001; // of the search; far from upstream's own, which count up from 1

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
			this._sourceColors = this._getValidColors(config.sourceColors);
			this._doApplySourceColors();
			this._doAlignParagraphs();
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

	static _getValidColors (colors) {
		const out = {};
		Object.entries(colors || {}).forEach(([source, color]) => {
			const m = /^#?([0-9a-f]{6}|[0-9a-f]{3})$/i.exec(`${color}`.trim());
			if (source && m) out[source] = `#${m[1]}`;
		});
		return out;
	}

	static _getSourceClassname (source) {
		return `ve-source__${`${source}`.replace(/[^A-Za-z0-9-_]/g, "_")}`;
	}

	/**
	 * Color overrides, as CSS. They go in upstream's `vetools` layer with a more specific selector than upstream's own
	 * `.ve-source__X` rules: `!important` declarations in a layer beat unlayered ones, so an unlayered rule couldn't win.
	 */
	static _doApplySourceColors () {
		if (typeof document === "undefined") return;
		const rules = Object.entries(this._sourceColors).map(([source, color]) => {
			const clazz = this._getSourceClassname(source);
			return `html .${clazz}, html.ve-night-mode .${clazz} { color: ${color} !important; border-color: ${color} !important; text-decoration-color: ${color} !important; }`;
		});
		if (!rules.length) return;
		this._addStyle("source-colors", `@layer vetools {\n${rules.join("\n")}\n}`);
	}

	/**
	 * Under an inline name ("Darkvision. ..."), the site indents each paragraph after the first. In the custom books they line up,
	 * and the writer decides: an indented one starts with an em space (`tools/shared/text.js`).
	 */
	static _doAlignParagraphs () {
		if (typeof document === "undefined" || !this._faleriaSources.size) return;
		const selectors = [...this._faleriaSources].flatMap(source => {
			const ofSource = `[data-source="${source.replace(/["\\]/g, "\\$&")}" i]`;
			return [ofSource, `table:has(th${ofSource})`];
		});
		this._addStyle("paragraphs", `${selectors.join(",\n")} { --w-text-indent-inline-p: 0; }`);
	}

	static _addStyle (name, css) {
		const ele = document.createElement("style");
		ele.setAttribute("name", `styles-faleria-${name}`);
		ele.textContent = css;
		document.head.appendChild(ele);
	}

	/** A dot in the source's color, shown at the start of each source filter pill. */
	static getSourcePillDot (item) {
		const source = item?.item ?? item;
		if (!source || typeof document === "undefined") return null;
		const ele = document.createElement("span");
		ele.className = `${globalThis.Parser?.sourceJsonToSourceClassname?.(source) ?? this._getSourceClassname(source)} ve-mr-1`;
		ele.textContent = "\u25CF";
		return ele;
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

	// region Weights: the data has them in pounds; they are shown in lb or kg, as picked on this device (never in ounces)
	static getWeightUnit () {
		if (this._weightUnit) return this._weightUnit;
		try { this._weightUnit = localStorage.getItem(this._KEY_WEIGHT_UNIT); } catch (e) { /* not remembered then */ }
		return (this._weightUnit = this._weightUnit === "kg" ? "kg" : "lb");
	}

	/** "6½ lb." or "2.95 kg", for anything with a `weight` in pounds. */
	static getWeightText ({weight, weightNote}) {
		const isKg = this.getWeightUnit() === "kg";
		const amount = Number(weight) * (isKg ? this._KG_PER_LB : 1);
		const glyphs = !isKg && !Number.isInteger(amount) && Parser.numberToVulgar(amount, {isFallbackOnFractional: false});
		const ptAmount = glyphs || Number(amount.toFixed(amount < 0.1 ? 3 : 2)).toLocaleStringVe();
		return `${ptAmount} ${isKg ? "kg" : "lb."}${weightNote ? ` ${weightNote}` : ""}`;
	}

	/** The same as HTML, where a click on it switches the unit. */
	static getWeightHtml ({weight, weightNote}) {
		if (!weight) return "";
		return `<span class="faleria-weight" data-faleria-lbs="${Number(weight)}" title="Click to switch between lb and kg">${this.getWeightText({weight})}</span>${weightNote ? ` ${weightNote}` : ""}`;
	}

	/** Show the weight of an item in a cell of a list, and keep it in the picked unit. A filtered list takes its rows off the page, so these are remembered. */
	static showWeight (ele, item) {
		if (!item.weight) return void this._weightCells.delete(ele);
		this._weightCells.set(ele, item);
		ele.textContent = this.getWeightText(item);
	}

	static setWeightFilter (filter) { this._weightFilter = filter; }

	static _setWeightUnit (unit) {
		this._weightUnit = unit;
		try { localStorage.setItem(this._KEY_WEIGHT_UNIT, unit); } catch (e) { /* works until the page is closed */ }
		document.querySelectorAll("[data-faleria-lbs]").forEach(ele => ele.textContent = this.getWeightText({weight: ele.dataset.faleriaLbs}));
		this._weightCells.forEach((item, ele) => ele.textContent = this.getWeightText(item));
		// The labels of the filter are drawn again when its values change
		[this._weightFilter, this._weightFilter?._slider?._compCpy].filter(Boolean).forEach(comp => ["min", "max", "curMin", "curMax"].forEach(prop => comp._doFireHooks("state", prop, comp._state[prop], comp._state[prop])));
		document.querySelectorAll("[data-faleria-unit]").forEach(btn => btn.classList.toggle("ve-active", btn.dataset.faleriaUnit === unit));
	}

	/** Buttons for the unit on the items page: next to the search, or next to "Printer View" on a phone, where the search needs the room. */
	static addWeightSwitches () {
		this._addWeightSwitch(document.getElementById("reset"), "ve-mobile-sm__hidden");
		this._addWeightSwitch(document.getElementById("btn-book"), "ve-mobile-sm__visible ve-mr-2", "ve-btn-xs");
	}

	static _addWeightSwitch (eleNext, clazz, clazzBtn = "") {
		const wrp = document.createElement("div");
		wrp.className = `ve-btn-group ve-flex ve-no-shrink ${clazz}`;
		wrp.title = "Show weights in lb or kg";
		wrp.append(...["lb", "kg"].map(unit => {
			const btn = document.createElement("button");
			btn.type = "button";
			btn.className = `ve-btn ve-btn-default ${clazzBtn} ${unit === this.getWeightUnit() ? "ve-active" : ""}`;
			btn.dataset.faleriaUnit = unit;
			btn.textContent = unit;
			btn.addEventListener("click", () => this._setWeightUnit(unit));
			return btn;
		}));
		eleNext.before(wrp);
	}

	static initWeights () {
		this._addStyle("weight", `.faleria-weight { cursor: pointer; text-decoration: underline dotted; text-underline-offset: 2px; }`);
		document.addEventListener("click", evt => {
			if (evt.target.closest?.(".faleria-weight")) this._setWeightUnit(this.getWeightUnit() === "kg" ? "lb" : "kg");
		});
	}
	// endregion

	// region Aspirations: stored as character creation options, with a page of their own (`js/aspirations.js`)
	static isAspiration (ent) { return [ent?.optionType].flat().includes("Aspiration"); }

	/** What the site has to know about the page, for its links, search and pinned lists. */
	static initAspirations () {
		const page = this._PAGE_ASPIRATIONS;
		const id = this._CAT_ID_ASPIRATION;
		UrlUtil.URL_TO_HASH_BUILDER[page] = UrlUtil.URL_TO_HASH_BUILDER["charoption"];
		UrlUtil.PG_TO_NAME[page] = "Aspirations";
		UrlUtil.SUBLIST_PAGES[page] = true;
		UrlUtil.CAT_TO_PAGE[id] = page;
		UrlUtil.CAT_TO_HOVER_PAGE[id] = UrlUtil.PG_CHAR_CREATION_OPTIONS;
		Parser.CAT_ID_TO_FULL[id] = "Aspiration";
		Parser.CAT_ID_TO_PROP[id] = "charoption";
	}

	/** Aspirations under a category of their own in the search. */
	static getIndexables (IndexableFile) {
		return [new IndexableFile({
			category: this._CAT_ID_ASPIRATION,
			file: "charcreationoptions.json",
			listProp: "charoption",
			baseUrl: this._PAGE_ASPIRATIONS,
			isHover: true,
			include: ent => this.isAspiration(ent),
		})];
	}

	/** The data of the page with the other character creation options. A link to an Aspiration there leads to its own page. */
	static withoutAspirations (data) {
		const hashes = new Set((data.charoption || []).filter(ent => this.isAspiration(ent)).map(ent => UrlUtil.URL_TO_HASH_BUILDER["charoption"](ent)));
		const doRedirect = () => {
			if (hashes.has(window.location.hash.slice(1).split(",")[0].toLowerCase())) window.location.replace(`${this._PAGE_ASPIRATIONS}${window.location.hash}`);
		};
		window.addEventListener("hashchange", doRedirect);
		doRedirect();
		return {...data, charoption: (data.charoption || []).filter(ent => !this.isAspiration(ent))};
	}
	// endregion

	/** "dazed|FBG" for a condition of a custom book. Creatures name what they are immune to without a book, and the site then links to the Player's Handbook. */
	static getConditionUid (name) {
		if (Parser.CONDITIONS.includes(`${name}`.toLowerCase())) return name;
		const own = globalThis.BrewUtil2?.getBrewProcessedFromCache("condition").find(it => it.name.toLowerCase() === `${name}`.toLowerCase());
		return own ? `${name}|${own.source}` : name;
	}

	// region Schools of magic of Faleria, next to those of the books. The editor and the character app list them too (`tools/shared/symbols.js`)
	static _SCHOOLS = [{abv: "S", full: "Soulamancy", short: "Soul.", color: "#e06c00"}];

	static initSchools () {
		this._SCHOOLS.forEach(({abv, full, short}) => {
			Parser.SKL_ABVS.push(abv);
			Parser.SP_SCHOOL_ABV_TO_FULL[abv] = full;
			Parser.SP_SCHOOL_ABV_TO_SHORT[abv] = short;
			Parser.SP_SCHOOL_ABV_TO_CSS_CLASS[abv] = `ve-sp__school--${abv.toLowerCase()}`;
		});
		if (typeof document !== "undefined") this._addStyle("schools", this._SCHOOLS.map(({abv, color}) => `.${Parser.SP_SCHOOL_ABV_TO_CSS_CLASS[abv]} { color: ${color}; }`).join("\n"));
	}
	// endregion
};

globalThis.FaleriaUtil.initSchools();
globalThis.FaleriaUtil.initAspirations();

if (typeof window !== "undefined") {
	// Start loading immediately, so the config is (almost always) ready before any filters are built
	globalThis.FaleriaUtil.pInit().then(null);
	globalThis.FaleriaUtil.initWeights();
}
