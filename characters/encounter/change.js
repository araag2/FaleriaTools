import {addCreatures, find} from "../model/encounter/encounter.js";
import {h, labelled, pAsk, pAskText} from "../../tools/shared/dom.js";
import {removeFighter, rollInitiative, setInitiative} from "../model/encounter/turns.js";
import {linkToCreature} from "../texts.js";
import {pShowLink} from "../details.js";
import {pTypeAmount} from "./result.js";
import {showParty} from "./party.js";

/** What the DM can change about a fighter, for its menu in the list and next to its name. */

/** Those that come while the fight is on roll their initiative at once. */
export function join (session, fn) {
	session.change(fn);
	if (session.encounter.combat) session.amend(it => setInitiative(it, session.table, rollInitiative(it, session.table)));
}

const readWhole = txt => /^\s*[+\-−]?\d{1,4}\s*$/.test(txt) ? Number(txt.replace("−", "-")) : null;

export async function pAskInitiative (session, {id, name, initiative}) {
	const txt = await pAskText({title: `Initiative of ${name}`, label: "Initiative", value: `${initiative ?? ""}`});
	if (txt !== null && readWhole(txt) !== null) session.change(it => setInitiative(it, session.table, {[id]: readWhole(txt)}));
}

async function pRename (session, {id, name}) {
	const txt = await pAskText({title: `Another name for ${name}`, label: "Name", text: "Leave it empty for the usual one.", value: name});
	if (txt !== null && txt !== name) session.change(it => { find(it, id).name = txt || null; });
}

async function pChangeNumbers (session, {id, name, hp, ac}) {
	const field = value => h("input", {type: "text", inputMode: "numeric", value});
	const [hpField, acField] = [field(hp), field(ac)];
	const answer = await pAsk({
		title: `Numbers of ${name}`,
		content: h("div", {class: "fields"}, labelled("Hit points", hpField), labelled("Armor class", acField)),
		buttons: [["", "Cancel"], ["yes", "OK", "main"]],
		check: () => readWhole(hpField.value) > 0 && readWhole(acField.value) !== null ? "" : "Enter two numbers.",
	});
	if (!answer || (readWhole(hpField.value) === hp && readWhole(acField.value) === ac)) return;
	session.change(it => { find(it, id).changes = {hp: readWhole(hpField.value), ac: readWhole(acField.value)}; });
}

export function removeOne (session, {id, name}) {
	session.change(it => removeFighter(it, session.table, id));
	session.offerUndo(`${name} is gone.`);
}

export const menuOf = (session, fighter) => {
	const {id, side, hero, ref, own} = fighter;
	return [
		["Damage and healing", () => pTypeAmount(session, [id])],
		["Set initiative", () => pAskInitiative(session, fighter)],
		null,
		!!ref && ["Read the whole stat block", () => pShowLink(linkToCreature(ref))],
		!!hero && ["Edit your party", () => showParty(session)],
		!hero && ["Rename", () => pRename(session, fighter)],
		!hero && ["Change its numbers", () => pChangeNumbers(session, fighter)],
		!hero && ["One more of them", () => join(session, it => addCreatures(it, {side, ...ref ? {ref} : {own}}))],
		!hero && [side === "foe" ? "On the party's side" : "An enemy", () => session.change(it => { find(it, id).side = side === "foe" ? "ally" : "foe"; })],
		null,
		["Remove", () => removeOne(session, fighter), {isDanger: true}],
	];
};
