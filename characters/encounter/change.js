import {duplicate, find, ofItsKind, rename, setMinion} from "../model/encounter/encounter.js";
import {bringIn, keepInReserve, removeFighter, rollInitiative, setInitiative} from "../model/encounter/turns.js";
import {linkToCreature} from "../texts.js";
import {readWhole} from "../view.js";
import {sharing} from "./sharing.js";
import {pAskText} from "../../tools/shared/dom.js";
import {pShowLink} from "../details.js";
import {showParty} from "./party.js";
import {addBossPhase, startEditing} from "./edit.js";

/** What the DM can change about a fighter, for its menu in the list and next to its name. */

/** Those that come while the fight is on roll their initiative at once. */
export function join (session, fn) {
	session.change(fn);
	if (session.encounter.combat) session.amend(it => setInitiative(it, session.table, rollInitiative(it, session.table)));
}

export async function pAskInitiative (session, {id, name, initiative}) {
	const txt = await pAskText({title: `Initiative of ${name}`, label: "Initiative", value: `${initiative ?? ""}`});
	const value = txt === null ? null : readWhole(txt);
	if (value !== null) session.change(it => setInitiative(it, session.table, {[id]: value}));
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

/** Several at once: what `fn(encounter, table, id)` does to each, and what to say of one, or of several. */
function changeAll (session, fn, [one, several]) {
	const ids = [...session.ui.picked];
	const {name} = session.fighter(ids[0]);
	session.ui.picked.clear();
	// One after the other: with each that goes, it can be another one's turn
	ids.forEach((id, i) => session[i ? "amend" : "change"](it => fn(it, session.table, id)));
	session.offerUndo(ids.length > 1 ? `${ids.length} creatures ${several}.` : `${name} ${one}.`);
}
function makeMinions (session, ids, is) {
	session.ui.picked.clear();
	session.change(it => setMinion(it, ids, is));
}

/* ----- What players see of it ----- */

function setHidden (session, ids, isHidden) {
	const {name} = session.fighter(ids[0]);
	session.ui.picked.clear();
	session.change(it => { for (const id of ids) find(it, id).isHidden = isHidden; });
	session.offerUndo(`Players ${isHidden ? "don't see" : "see"} ${ids.length > 1 ? `these ${ids.length}` : name}${isHidden ? "" : " now"}.`);
}
async function pAskAlias (session, {id, name, alias}) {
	const txt = await pAskText({title: `What players call ${name}`, label: "Name", text: "They see this name instead, without a picture. Leave it empty for the usual one.", value: alias ?? ""});
	if (txt !== null && txt !== (alias ?? "")) session.change(it => { find(it, id).alias = txt || null; });
}
/** Only once the DM knows what it is about. */
const itemsForPlayers = (session, fighter) => sharing.isKnown ? [
	[fighter.isHidden ? "Show it to players" : "Hide it from players", () => setHidden(session, [fighter.id], !fighter.isHidden)],
	["Another name for players", () => pAskAlias(session, fighter)],
	null,
] : [];

export function menuOfPicked (session) {
	const all = [...session.ui.picked].map(id => session.fighter(id));
	const monsters = all.filter(it => !it.hero);
	const waiting = all.filter(it => it.isReserve);
	const isAny = monsters.some(it => !it.isMinion);
	const isSeen = monsters.some(it => !it.isHidden);
	return [
		monsters.length > 0 && [isAny ? "Make them minions" : "No minions any more", () => makeMinions(session, monsters.map(it => it.id), isAny)],
		sharing.isKnown && monsters.length > 0 && [isSeen ? "Hide from players" : "Show to players", () => setHidden(session, monsters.map(it => it.id), isSeen)],
		waiting.length > 0 && ["Bring into the fight", () => { session.ui.picked.clear(); bringThem(session, waiting.map(it => it.id)); }],
		waiting.length < all.length && ["Put in reserve", () => changeAll(session, keepInReserve, ["is in reserve", "are in reserve"])],
		null,
		["Remove", () => changeAll(session, removeFighter, ["is gone", "are gone"]), {isDanger: true}],
	];
}

/** One that is a minion drops with any damage. */
function minionItem (session, {id, base, isMinion}) {
	const all = ofItsKind(session.encounter, find(session.encounter, id)).map(it => it.id);
	const label = isMinion ? "Not a minion" : "Make it a minion";
	return all.length > 1
		? [label, [["Only this one", () => makeMinions(session, [id], !isMinion)], [`All ${all.length} × ${base}`, () => makeMinions(session, all, !isMinion)]]]
		: [label, () => makeMinions(session, all, !isMinion)];
}

/** The next clicks add others, to change them all at once. The list shows what can be done with them. */
function pickMore (session, id) {
	session.ui.picked.add(id);
	Object.assign(session.ui, {isPickingMore: true, isOpen: false});
	session.show();
}

const COPIES = [1, 2, 3, 4, 5, 6, 8, 10];

export const menuOf = (session, fighter) => {
	const {id, side, hero, ref, isMissing, isMinion, isReserve} = fighter;
	return [
		isReserve ? ["Bring into the fight", () => bringThem(session, [id])] : ["Set initiative", () => pAskInitiative(session, fighter)],
		!isReserve && ["Put in reserve", () => putInReserve(session, fighter)],
		["Select several", () => pickMore(session, id)],
		null,
		!!ref && ["Read the whole stat block", () => pShowLink(linkToCreature(ref))],
		!!hero && ["Edit your party", () => showParty(session)],
		!hero && ["Rename", () => pRename(session, fighter)],
		!hero && !isMissing && ["Change its numbers", () => startEditing(session, id)],
		!hero && ["Duplicate", COPIES.map(count => [`${count} more`, () => duplicateOne(session, fighter, count)])],
		!hero && !isMissing && minionItem(session, fighter),
		!hero && !isMissing && !isMinion && ["Add a boss phase", () => addBossPhase(session, fighter)],
		!hero && [side === "foe" ? "On the party's side" : "An enemy", () => session.change(it => { find(it, id).side = side === "foe" ? "ally" : "foe"; })],
		null,
		...hero ? [] : itemsForPlayers(session, fighter),
		["Remove", () => removeOne(session, fighter), {isDanger: true}],
	];
};
