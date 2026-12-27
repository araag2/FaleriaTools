"use strict";

/** The filters of the Aspirations page (not part of upstream 5etools). */
class PageFilterAspirations extends PageFilterBase {
	static _ANY_CLASS = "Any Class";

	constructor () {
		super();
		this._classFilter = new Filter({header: "Levels Up To", items: []});
		this._miscFilter = new Filter({
			header: "Miscellaneous",
			items: ["Has Images", "Has Info"],
			isMiscFilter: true,
			deselFn: PageFilterBase.defaultMiscellaneousDeselFn.bind(PageFilterBase),
		});
	}

	static mutateForFilters (ent) {
		this._mutateForFilters_commonSources(ent);

		const classes = ent.foundryFlags?.faleria?.aspiration?.levelsUpTo ?? [];
		ent._fLevelsUpTo = classes.length ? classes.map(uid => uid.split("|")[0]).sort(SortUtil.ascSortLower) : [PageFilterAspirations._ANY_CLASS];
		ent._slLevelsUpTo = ent._fLevelsUpTo.join(", ");

		this._mutateForFilters_commonMisc(ent);
	}

	addToFilters (ent, isExcluded) {
		if (isExcluded) return;

		this._sourceFilter.addItem(ent._fSources);
		this._classFilter.addItem(ent._fLevelsUpTo);
		this._miscFilter.addItem(ent._fMisc);
	}

	async _pPopulateBoxOptions (opts) {
		opts.filters = [
			this._sourceFilter,
			this._classFilter,
			this._miscFilter,
		];
	}

	toDisplay (values, ent) {
		return this._filterBox.toDisplay(
			values,
			ent._fSources,
			ent._fLevelsUpTo,
			ent._fMisc,
		);
	}
}

globalThis.PageFilterAspirations = PageFilterAspirations;
