"use strict";

/**
 * The Aspirations page (not part of upstream 5etools): what a character is at level 0, before it has a class.
 * They are stored as character creation options (`charoption`) of the type "Aspiration", see `tools/editor/types/aspiration.js`.
 */
class AspirationsSublistManager extends SublistManager {
	static _getRowTemplate () {
		return [
			new SublistCellTemplate({
				name: "Name",
				css: "ve-bold ve-col-4 ve-pl-0 ve-pr-1",
				colStyle: "",
			}),
			new SublistCellTemplate({
				name: "Levels Up To",
				css: "ve-col-8 ve-pl-1 ve-pr-0",
				colStyle: "",
			}),
		];
	}

	pGetSublistItem (ent, hash) {
		const cellsText = [ent.name, ent._slLevelsUpTo];

		const ele = veT`<div class="ve-lst__row ve-lst__row--sublist ve-flex-col">
			<a href="#${hash}" class="ve-lst__row-border ve-lst__row-inner">
				${this.constructor._getRowCellsHtml({values: cellsText})}
			</a>
		</div>`
			.vee.onn("contextmenu", evt => this._handleSublistItemContextMenu(evt, listItem))
			.vee.onn("click", evt => this._listSub.doSelect(listItem, evt));

		const listItem = new ListItem({
			id: hash,
			ele,
			name: ent.name,
			values: {
				source: Parser.sourceJsonToAbv(ent.source),
				...ListItem.getCommonValues(ent),
				levelsUpTo: ent._slLevelsUpTo,
			},
			data: {
				hash,
				page: ent.page,
				entity: ent,
				mdRow: [...cellsText],
			},
		});
		return listItem;
	}
}

class AspirationsPage extends ListPage {
	constructor () {
		super({
			dataSource: DataUtil.charoption.loadJSON.bind(DataUtil.charoption),

			pFnGetFluff: Renderer.charoption.pGetFluff.bind(Renderer.charoption),

			pageFilter: new globalThis.PageFilterAspirations(),

			dataProps: ["charoption"],

			bookViewOptions: {
				nameSingular: "aspiration",
				namePlural: "aspirations",
				pageTitle: "Aspirations Book View",
			},
		});
	}

	async _pOnLoad_pGetData () {
		const data = await super._pOnLoad_pGetData();
		return {...data, charoption: (data.charoption || []).filter(ent => globalThis.FaleriaUtil.isAspiration(ent))};
	}

	getListItem (ent, ix, isExcluded, hash) {
		this._pageFilter.mutateAndAddToFilters(ent, isExcluded);

		const source = Parser.sourceJsonToAbv(ent.source);

		const fnGetEle = () => this._getListItemEle({
			listItem,
			isExcluded,
			html: `<a href="#${hash}" class="ve-lst__row-border ve-lst__row-inner">
				<span class="ve-bold ve-col-4 ve-pl-0 ve-pr-1">${ent.name}</span>
				<span class="ve-col-6 ve-px-1">${ent._slLevelsUpTo}</span>
				<span class="ve-col-2 ve-text-center ve-pl-1 ve-pr-0 ${Parser.sourceJsonToSourceClassname(ent.source)}" title="${Parser.sourceJsonToFull(ent.source)}">${source}</span>
			</a>`,
		});

		const listItem = new ListItem({
			id: ix,
			fnGetEle,
			name: ent.name,
			values: {
				source,
				...ListItem.getCommonValues(ent),
				levelsUpTo: ent._slLevelsUpTo,
			},
			data: {
				hash,
				page: ent.page,
				isExcluded,
			},
		});

		return listItem;
	}

	_renderStats_doBuildStatsTab ({ent}) {
		this._pgContent.vee.empty().vee.appends(RenderCharCreationOptions.getRenderedCharCreationOption(ent));
	}
}

const aspirationsPage = new AspirationsPage();
aspirationsPage.sublistManager = new AspirationsSublistManager();
window.addEventListener("load", () => aspirationsPage.pOnLoad());

globalThis.dbg_page = aspirationsPage;
