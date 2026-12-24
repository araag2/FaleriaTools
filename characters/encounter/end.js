import {carryOver, isHurt, rested} from "../model/encounter/party.js";
import {endCombat, resetFight} from "../model/encounter/turns.js";
import {find} from "../model/encounter/encounter.js";
import {saveParty} from "./party.js";
import {toast} from "../../tools/shared/dom.js";

/** The end of a fight: the party goes into the next one as hurt as it is, until it rests. */

const clearUi = ({ui}) => Object.assign(ui, {roll: null, mode: null});

/** After a long rest: also in this encounter, unless they are fighting. */
export function restParty (session) {
	saveParty(session, rested(session.party));
	if (session.encounter.combat) return session.show();
	session.change(it => { for (const {id, hero} of session.table.fighters) if (hero) Object.assign(find(it, id), {damage: 0, temp: 0}); });
	session.offerUndo("The party has all its hit points again.");
}

export function endFight (session) {
	clearUi(session);
	if (session.party) saveParty(session, carryOver(session.party, session.table));
	session.change(it => endCombat(it, session.table));
	const isPartyHurt = !!session.party && isHurt(session.party);
	session.offerUndo(isPartyHurt ? "The fight is over. The party is as hurt in the next one, until it rests." : "The fight is over.", isPartyHurt && ["Long rest", () => restParty(session)]);
}
export function reset (session) {
	clearUi(session);
	session.change(resetFight);
	session.offerUndo("Everyone is as before the fight.");
}

/** Once the last enemy is down */
export function offerEnd (session) { toast("All enemies are down.", ["End the fight", () => endFight(session)]); }
