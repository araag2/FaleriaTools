import {duplicate, find, rename} from "../model/encounter/encounter.js";
import {bringIn, keepInReserve, removeFighter, rollInitiative, setInitiative} from "../model/encounter/turns.js";
import {linkToCreature} from "../texts.js";
import {pAskText} from "../../tools/shared/dom.js";
import {pShowLink} from "../details.js";
import {showParty} from "./party.js";
import {startEditing} from "./edit.js";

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

async function pRename (session, {id, name, base}) {
	const txt = await pAskText({title: `Another name for ${name}`, label: "Name", text: "Leave it empty for the usual one.", value: base});
	if (txt !== null && txt !== base) session.change(it => rename(it, id, txt.trim() || null));
}

/** Out of the reserve. */
export function bringThem (session, ids) {
	const [{name}] = ids.map(id => session.fighter(id));
	join(session, it => bringIn(it, session.table, ids));
	session.offerUndo(ids.length > 1 ? `${ids.length} creatures join the fight.` : `${name} joins the fight.`);
}
function putInReserve (session, {id, name}) {
	session.change(it => keepInReserve(it, session.table, id));
	session.offerUndo(`${name} is in reserve.`);
}

/** More that are just like it, with all that the DM changed. */
function duplicateOne (session, {id, base}, count) {
	join(session, it => duplicate(it, id, count));
	session.offerUndo(`${count > 1 ? `${count} × ` : ""}${base} added.`);
}

export function removeOne (session, {id, name}) {
	session.change(it => removeFighter(it, session.table, id));
	session.offerUndo(`${name} is gone.`);
}

const COPIES = [1, 2, 3, 4, 5, 6, 8, 10];

export const menuOf = (session, fighter) => {
	const {id, side, hero, ref, isMissing, isReserve} = fighter;
	return [
		isReserve ? ["Bring into the fight", () => bringThem(session, [id])] : ["Set initiative", () => pAskInitiative(session, fighter)],
		!isReserve && ["Put in reserve", () => putInReserve(session, fighter)],
		null,
		!!ref && ["Read the whole stat block", () => pShowLink(linkToCreature(ref))],
		!!hero && ["Edit your party", () => showParty(session)],
		!hero && ["Rename", () => pRename(session, fighter)],
		!hero && !isMissing && ["Change its numbers", () => startEditing(session, id)],
		!hero && ["Duplicate", COPIES.map(count => [`${count} more`, () => duplicateOne(session, fighter, count)])],
		!hero && [side === "foe" ? "On the party's side" : "An enemy", () => session.change(it => { find(it, id).side = side === "foe" ? "ally" : "foe"; })],
		null,
		["Remove", () => removeOne(session, fighter), {isDanger: true}],
	];
};
