import {TYPES} from "../creature.js";
import {bookShort, statBlock} from "../texts.js";
import {colored, symbol} from "../../tools/shared/symbols.js";
import {h, icon, labelled, logError, pAsk, toast} from "../../tools/shared/dom.js";
import {newCreature, numberOf, typeOf} from "../model/creatures.js";
import {addCreatures} from "../model/encounter/encounter.js";
import {drawStepper} from "../uses.js";
import {join} from "./change.js";
import {segments} from "../view.js";
import {sentence} from "../model/rules.js";
import {showBrowser} from "../browse.js";

/** Adding monsters: from the books, or typed in. */

const RATINGS = ["0", "1/8", "1/4", "1/2", ...Array.from({length: 30}, (_, i) => `${i + 1}`)];
const crOf = ({cr}) => cr?.cr ?? cr;

const readNumber = ({value}) => /^\s*\d{1,4}\s*$/.test(value) ? Number(value) : null;

/** One that isn't in the books: only its name and numbers. */
async function pAskOwn () {
	const name = h("input", {type: "text", placeholder: "Bandit, wall, summoned beast..."});
	const [hp, ac, initiative] = ["10", "12", "0"].map(value => h("input", {type: "text", inputMode: "numeric", value}));
	const answer = await pAsk({
		title: "Make your own",
		content: h("div", {class: "own-creature"}, labelled("Name", name), labelled("Hit points", hp), labelled("Armor class", ac), labelled("Initiative bonus", initiative)),
		buttons: [["", "Cancel"], ["yes", "Add", "main"]],
		check: () => !name.value.trim() ? "Give it a name." : readNumber(hp) && readNumber(ac) !== null && !Number.isNaN(Number.parseInt(initiative.value)) ? "" : "Hit points, armor class and initiative are numbers.",
	});
	if (!answer) return null;
	return {...newCreature({name: name.value.trim()}), hp: readNumber(hp), ac: readNumber(ac), initiative: {bonus: Number.parseInt(initiative.value), mode: null}, parts: []};
}

export function showAdd (session) {
	const {books} = session;
	let side = "foe";
	let count = 1;
	/** Which creatures are there: null while the usual ones load, then "usual", and "loading", "all" or "failed" for the other books. */
	let state = null;

	const counter = h("span", {});
	const setCount = to => {
		count = to;
		counter.replaceChildren(drawStepper({value: count, key: "add/count", less: count > 1 ? () => setCount(count - 1) : null, more: () => setCount(count + 1), labels: ["One less", "One more"]}));
	};
	setCount(1);
	const sides = h("span", {});
	const setSide = to => {
		side = to;
		sides.replaceChildren(segments([["foe", "Enemies"], ["ally", "Allies"]], side, setSide, {key: "add/side"}));
	};
	setSide(side);

	const add = (more, name) => {
		const added = count;
		join(session, it => addCreatures(it, {count: added, side, ...more}));
		session.offerUndo(`${added > 1 ? `${added} × ` : ""}${name} added.`);
		setCount(1);
	};
	const pLoad = async (to, opts) => {
		try {
			await books.pLoadCreatures(null, opts);
			state = to;
		} catch (e) {
			state = "failed";
			toast("Some books couldn't be loaded. Are you online?");
			logError(e);
		}
		refresh();
	};

	const refresh = showBrowser({
		title: "Add monsters",
		kind: "monster",
		hidden: "Also from all other books, about 4,700 creatures",
		filters: TYPES.map(it => [sentence(it), ent => typeOf(ent) === it]),
		more: [{all: "Any challenge", filters: RATINGS.map(it => [`Challenge ${it}`, ent => numberOf(crOf(ent)) === numberOf(it)])}],
		getList: ({isWithHidden}) => {
			if (isWithHidden && state === "usual") {
				state = "loading";
				pLoad("all", {isAll: true});
			}
			const all = books.creatures({isWithHidden: true});
			return isWithHidden ? all : all.filter(it => books.isUsual(it));
		},
		isLoading: () => !state || state === "loading",
		drawInfo: ent => [colored(h("span", {class: "creature-type"}, symbol("creature", typeOf(ent) ?? "")), "creature", typeOf(ent)), !!ent.cr && h("span", {}, `CR ${crOf(ent)}`), h("span", {class: "book"}, bookShort(ent.source))],
		drawText: statBlock,
		add: ent => add({ref: `${ent.name}|${ent.source}`}, ent.name),
		top: h("div", {class: "summon-top"},
			sides,
			h("span", {class: "summon-count"}, "How many", counter),
			h("button", {type: "button", class: "text-button", onclick: async () => { const own = await pAskOwn(); if (own) add({own}, own.name); }}, icon("add"), "Make your own"),
		),
	});
	pLoad("usual");
}
