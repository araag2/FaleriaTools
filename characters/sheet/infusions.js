import {canInfuse, endInfusion, infuse, madeBy} from "../model/infusions.js";
import {h, icon, menuButton, pAskText, toast} from "../../tools/shared/dom.js";
import {addItems, drawIcon} from "./items.js";
import {bringNamed} from "./summons.js";
import {copyItem} from "../model/equipment.js";
import {sentence} from "../model/rules.js";
import {showDetails} from "../details.js";
import {toText} from "../texts.js";

/** The infusions of artificers: which items have one now, and putting them in others. */

/** One that makes a thing or a creature of its own. */
const isMade = ({infusion}) => !!infusion.creature || !!infusion.isCopy;
const placeOf = ({character}, feature) => character.state.infused.find(it => it.ref === feature.ref);

/** `target` is as infuse() takes it: {item}, {name}, or a new item. */
function start (session, feature, target) {
	let ended = [];
	session.change(it => { ended = infuse(it, session.sheet, feature, target); });
	const now = placeOf(session, feature);
	const item = session.sheet.allItems.find(it => it.id === now?.item);
	toast([
		isMade(feature) ? `${feature.name} is ready.` : `${feature.name} now works in: ${now.name}.`,
		ended.length && `That was one too many: the infusion of ${ended.join(", ")} has ended.`,
		item?.reqAttune && (item.isAttuned ? "You are attuned to it." : "It needs attunement, and you have no room for more."),
	].filter(Boolean).join(" "), ["Undo", () => session.undo()]);
}

/** With something to pick, such as a type of damage, there is one more menu. */
const withPick = (session, feature, target) => {
	const {pick} = feature.infusion;
	return pick ? pick.options.map(it => [sentence(it), () => start(session, feature, {...target, pick: it})]) : () => start(session, feature, target);
};

async function pInfuseOther (session, feature) {
	const name = await pAskText({title: feature.name, text: "For an item of someone else. It counts for how many you can have at once.", label: "Which item", placeholder: "Shield of a friend", yes: "Infuse"});
	if (name) start(session, feature, {name});
}

function useButton (session, feature) {
	const {ref, name, infusion} = feature;
	const at = placeOf(session, feature);
	const props = {"class": "wear", "data-key": `infuse/${ref}`};
	const button = (label, onclick) => h("button", {type: "button", onclick, ...props}, label);
	if (at) return button("End", () => { session.change(it => endInfusion(it, at.id)); toast(isMade(feature) ? `${at.name} is gone.` : `${name} no longer works in: ${at.name}.`, ["Undo", () => session.undo()]); });
	if (infusion.creature) return button("Make it", () => { start(session, feature, {name: infusion.creature}); bringNamed(session, infusion.creature); });
	if (infusion.isCopy) {
		return button("Make it", () => {
			const ent = session.books.get("item", madeBy(ref));
			if (ent) start(session, feature, {item: copyItem(ent), isNew: true});
			else toast("The items are still loading. Try again in a moment.");
		});
	}
	return menuButton(["Infuse", icon("down")], () => {
		const fits = session.sheet.allItems.filter(it => canInfuse(infusion, it) && !it.infusedWith);
		return [
			...fits.map(it => [[drawIcon(it), it.name], withPick(session, feature, {item: it})]),
			!!fits.length && null,
			!!infusion.mundane && [`New: ${infusion.mundane.name}`, () => start(session, feature, {item: infusion.mundane, isNew: true})],
			!infusion.mundane && !fits.length && [[icon("add"), "Add an item for it"], () => addItems(session)],
			["Someone else's item...", () => pInfuseOther(session, feature)],
		];
	}, {...props, title: `Use ${name}`});
}

function drawInfusion (session, feature) {
	const at = placeOf(session, feature);
	const note = at ? [isMade(feature) ? "Made" : `In: ${at.name}`, at.pick && sentence(at.pick)].filter(Boolean).join(" · ") : "Not in use";
	return h("div", {class: `line ${at ? "is-used" : ""}`},
		h("button", {type: "button", class: "line-main", onclick: () => showDetails({title: feature.name, subtitle: "Infusion", content: toText(feature.entries)})}, h("span", {class: "line-name"}, feature.name, h("small", {}, note))),
		useButton(session, feature),
	);
}

export const infusions = {
	title: "Infusions",
	isShown: ({sheet}) => !!sheet.infusions.known.length,
	draw: session => {
		const {known, max} = session.sheet.infusions;
		const {length} = session.character.state.infused;
		return [
			h("p", {class: length > max ? "is-problem" : "hint"}, `${length} of ${max} items infused. You can change them after a long rest.`),
			h("div", {}, known.map(it => drawInfusion(session, it))),
		];
	},
};

/** For the menu of an item: the infusions that fit it, or the one that it has. */
export function infuseMenu (session, item) {
	const {infusions: {known}} = session.sheet;
	const at = session.character.state.infused.find(it => it.item === item.id);
	if (at) return [["End the infusion", () => session.change(it => endInfusion(it, at.id))]];
	const fits = known.filter(it => canInfuse(it.infusion, item));
	return fits.length ? [["Infuse with", fits.map(it => [it.name, withPick(session, it, {item})])]] : [];
}
