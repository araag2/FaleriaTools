import {canMark, toggleMark} from "../model/marks.js";
import {h, icon, menuButton} from "../../tools/shared/dom.js";
import {isWeapon} from "../model/equipment.js";
import {sentence} from "../model/rules.js";

/** Weapons that a feature works with: which one is the hex weapon, the pact weapon, or bonded. */

const toggle = (session, mark, {id}) => session.change(it => toggleMark(it, session.sheet, mark, id));

/** "Hex weapon", "Kensei weapon" */
export const marksOf = ({sheet}, item) => (item?.marks ?? []).map(id => sheet.marks.find(it => it.id === id)?.label ?? `${sentence(id)} weapon`);

/** For a weapon: a button for each feature that it can be picked for. */
export const markButtons = (session, item) => session.sheet.marks.filter(it => canMark(it, item)).map(mark => {
	const isIt = !!item.marks?.includes(mark.id);
	return h("button", {"type": "button", "class": "wear", "ariaPressed": `${isIt}`, "title": isIt ? "Take it back" : `Make it your ${mark.label.toLowerCase()}`, "data-key": `${item.id}/${mark.id}`, "onclick": () => toggle(session, mark, item)}, mark.label);
});

/** For the feature: which weapons it works with now, as a menu with those that it can. */
export function markPicker (session, {marks: own}) {
	const mark = own?.label && session.sheet.marks.find(it => it.id === own.id);
	if (!mark) return null;
	const {items} = session.sheet;
	const now = items.filter(it => it.marks?.includes(mark.id));
	const fits = items.filter(it => isWeapon(it) && canMark(mark, it));
	return h("div", {class: "mark-picker"}, h("span", {}, mark.label), menuButton([now.map(it => it.name).join(", ") || "None", icon("down")], () => fits.length
		? fits.map(it => [it.name, () => toggle(session, mark, it), {isCurrent: now.includes(it)}])
		: [["None of your weapons can be it", () => {}]], {"class": "wear", "data-key": `mark/${mark.id}`}));
}
