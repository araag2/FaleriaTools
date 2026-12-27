import {PageGeneratorListBase} from "./generate-pages-page-generator.js";
import {HtmlGeneratorListButtons} from "./generate-pages-html-generator.js";

/** Pages of FaleriaTools that upstream doesn't have. */

class _PageGeneratorListAspirations extends PageGeneratorListBase {
	_page = "aspirations.html";
	_pageTitle = "Aspirations";
	_scriptIdentList = "aspirations";
	_isHasRenderer = false;
	_scriptsRenderAdditional = ["render-charcreationoptions.js"];

	_btnsList = [
		HtmlGeneratorListButtons.getBtn({width: "4", sortIdent: "name", text: "Name"}),
		HtmlGeneratorListButtons.getBtn({width: "6", sortIdent: "levelsUpTo", text: "Levels Up To"}),
		HtmlGeneratorListButtons.getBtnSource(),
	];

	_btnsSublist = [
		HtmlGeneratorListButtons.getBtn({width: "4", sortIdent: "name", text: "Name"}),
		HtmlGeneratorListButtons.getBtn({width: "8", sortIdent: "levelsUpTo", text: "Levels Up To"}),
	];
}

export const PAGE_GENERATORS_FALERIA = [
	new _PageGeneratorListAspirations(),
];
