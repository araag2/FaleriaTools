import {makeHandle, phone} from "./layout.js";
import {drawFighter} from "./fighter.js";
import {fill} from "../view.js";
import {h} from "../../tools/shared/dom.js";

/** The stat blocks next to each other: those that are pinned, and the one that the DM looks at. A phone only shows the latter. */

const LEAST_WIDTH = 280;
const LIVE = "live";

/** The stat blocks, with `draw` to bring them up to date, and `settle` for once they are laid out. */
export function makeStage (session) {
	const el = h("div", {class: "stage"});
	/** The places: {pane, handle} by the id of who is pinned there, or LIVE. */
	const places = new Map();
	/** Who was in each at last. */
	let was = new Map();

	const setShares = shares => {
		for (const [key, share] of Object.entries(shares)) places.get(key).pane.style.flexGrow = share;
	};
	/** The line after a pane: it makes that one wider and the next one narrower. */
	const makeLine = key => {
		let next;
		let shares;
		return makeHandle("Width of the stat blocks", {
			start: () => {
				const keys = [...was.keys()];
				next = keys[keys.indexOf(key) + 1];
				return [key, next].map(it => places.get(it).pane).map(it => ({width: it.offsetWidth, share: Number(it.style.flexGrow)}));
			},
			move: ([a, b], by) => {
				const width = a.width + b.width;
				const share = (a.share + b.share) * Math.max(LEAST_WIDTH, Math.min(width - LEAST_WIDTH, a.width + by)) / width;
				setShares(shares = {[key]: share, [next]: a.share + b.share - share});
			},
			end: () => { if (shares) session.look(view => { view.shares = {...view.shares, ...shares}; }); },
			reset: () => session.look(view => { view.shares = {}; }),
		});
	};
	const placeOf = key => {
		if (!places.has(key)) places.set(key, {pane: h("section", {"class": "fighter-pane", "data-scroll": `pane/${key}`}), handle: makeLine(key)});
		return places.get(key);
	};

	/** [key, fighter] for each place. The one that is shown stays in the last one when it is a pinned one that the DM clicks. */
	const listPlaces = () => {
		const {shown, ui, encounter: {view}} = session;
		const pins = phone.matches ? [] : (view.pins ?? []).filter(id => session.fighter(id));
		if (shown && !pins.includes(shown.id)) ui.kept = shown.id;
		const live = !pins.includes(ui.kept) && session.fighter(ui.kept);
		return [...pins.map(id => [id, session.fighter(id)]), ...live ? [[LIVE, live]] : []];
	};

	/** While the DM types in the editor, that one stays as it is. */
	const draw = ({isTyping = false} = {}) => {
		const list = listPlaces();
		const {shares = {}} = session.encounter.view;
		for (const [key, fighter] of list) {
			const {pane} = placeOf(key);
			pane.dataset.fighter = fighter.id;
			pane.style.flexGrow = list.length > 1 ? shares[key] ?? 1 : 1;
			pane.classList.toggle("is-shown", list.length > 1 && fighter.id === session.shown?.id);
			pane.classList.toggle("is-current", fighter.id === session.table.current?.id);
			if (!isTyping || fighter.id !== session.ui.editing?.id) fill(pane, drawFighter(session, fighter, key));
		}
		const keys = list.map(([key]) => key);
		if (`${keys}` !== `${[...was.keys()]}` || !el.hasChildNodes()) fill(el, keys.map((key, i) => [places.get(key).pane, i < keys.length - 1 && places.get(key).handle]));
		for (const key of places.keys()) if (!keys.includes(key)) places.delete(key);
		const before = was;
		was = new Map(list.map(([key, {id}]) => [key, id]));
		return {isNew: before.get(LIVE) !== was.get(LIVE)};
	};

	/** Show the top of a new one, and point at the part that the DM looks for. */
	const settle = ({isNew}) => {
		if (isNew) places.get(LIVE)?.pane.scrollTo(0, 0);
		const {ui, shown} = session;
		if (!ui.marked) return;
		const part = [...el.querySelectorAll(`[data-fighter="${shown?.id}"] :is([data-part], [data-unit])`)].find(it => (it.dataset.part ?? it.dataset.unit) === ui.marked);
		ui.marked = null;
		part?.scrollIntoView({block: "nearest"});
		part?.animate([{background: "var(--accent-soft)", boxShadow: "0 0 0 6px var(--accent-soft)"}, {}], {duration: 1400, easing: "ease-in"});
	};
	return {el, draw, settle};
}
