import {TYPES} from "../creature.js";
import {bookShort, statBlock} from "../texts.js";
import {colored, symbol} from "../../tools/shared/symbols.js";
import {h, icon, labelled, logError, pAsk, toast} from "../../tools/shared/dom.js";
import {crOf, numberOf, typeOf} from "../model/creatures.js";
import {addCreatures} from "../model/encounter/encounter.js";
import {makeCounter} from "../uses.js";
import {goBack} from "../details.js";
import {join} from "./change.js";
import {newEntry} from "../model/encounter/monster.js";
import {readWhole, segments} from "../view.js";
import {sentence} from "../model/rules.js";
import {showBrowser} from "../browse.js";
import {startEditing} from "./edit.js";

/** Adding monsters: from the books, or typed in. */

const RATINGS = ["0", "1/8", "1/4", "1/2", ...Array.from({length: 30}, (_, i) => `${i + 1}`)];

/** One that isn't in the books: its name and numbers, and whether the DM wants to go on with what it can do. */
async function pAskOwn () {
	const name = h("input", {type: "text", placeholder: "Bandit, wall, summoned beast..."});
	const [hp, ac, initiative] = ["10", "12", "0"].map(value => h("input", {type: "text", inputMode: "numeric", value}));
	const read = () => {
		const [hpNow, acNow, bonus] = [hp, ac, initiative].map(it => readWhole(it.value));
		return hpNow > 0 && acNow !== null && acNow >= 0 && bonus !== null ? {hp: hpNow, ac: acNow, initiative: bonus} : null;
	};
	const answer = await pAsk({
		title: "Make your own",
		content: h("div", {class: "own-creature"}, labelled("Name", name), labelled("Hit points", hp), labelled("Armor class", ac), labelled("Initiative bonus", initiative)),
		buttons: [["", "Cancel"], ["more", "Add, and give it attacks"], ["yes", "Add", "main"]],
		check: () => !name.value.trim() ? "Give it a name." : read() ? "" : "Hit points, armor class and initiative are numbers.",
	});
	if (!answer) return null;
	return {own: newEntry({name: name.value.trim(), ...read()}), isMore: answer === "more"};
}

export function showAdd (session) {
	const {books} = session;
	let side = "foe";
	/** Which creatures are there: null while the usual ones load, then "usual", and "loading", "all" or "failed" for the other books. */
	let state = null;

	const counter = makeCounter("add/count");
	const sides = h("span", {});
	const setSide = to => {
		side = to;
		sides.replaceChildren(segments([["foe", "Enemies"], ["reserve", h("span", {title: "They are ready, and join the fight when you bring them in"}, "In reserve")], ["ally", "Allies"]], side, setSide, {key: "add/side"}));
	};
	setSide(side);

	/** Gives the new ones. */
	const add = (more, name) => {
		let added;
		const count = counter.get();
		join(session, it => { added = addCreatures(it, {count, ...side === "reserve" ? {isReserve: true} : {side}, ...more}); });
		session.offerUndo(`${count > 1 ? `${count} × ` : ""}${name} ${side === "reserve" ? "waiting in reserve" : "added"}.`);
		counter.set(1);
		return added;
	};
	const pAddOwn = async () => {
		const {own, isMore} = await pAskOwn() ?? {};
		if (!own) return;
		const [{id}] = add({own}, own.name);
		if (!isMore) return;
		goBack();
		startEditing(session, id);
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
			h("span", {class: "summon-count"}, "How many", counter.el),
			h("button", {type: "button", class: "text-button", onclick: pAddOwn}, icon("add"), "Make your own"),
		),
	});
	pLoad("usual");
}
