import {Session} from "../session.js";
import {buildEncounter} from "../model/encounter/build.js";
import {describeCreature} from "../texts.js";
import {hideToast, logError, toast} from "../../tools/shared/dom.js";
import {keepHarmless} from "../model/encounter/log.js";
import {newEncounter} from "../model/encounter/encounter.js";
import {readCreature} from "../model/creatures.js";

/** The encounter that is open. */

/** Creatures as the books have them, read once. */
const CREATURES = new WeakMap();
function creatureOf (ent) {
	if (!CREATURES.has(ent)) CREATURES.set(ent, {...readCreature(ent), ...describeCreature(ent), ent});
	return CREATURES.get(ent);
}

/**
 * It needs the `books`, with the creatures of the encounter loaded, its `party` or null, and `parties`, where those are saved.
 * In `ui`, the page remembers:
 *   shown      the id of the fighter that the DM looks at, or null for the one whose turn it is. `isOpen` is whether a phone shows it
 *   picked     the ids of those that get the same damage or healing
 *   mode       "Advantage" or "Disadvantage" for the next roll
 *   roll       the last roll: see result.js
 *   openParts  what the DM opened or closed the text of
 *   marked     the id of a part to point at, once
 *   kept       the id of the last one that was shown without being pinned
 */
export class EncounterSession extends Session {
	ui = {shown: null, isOpen: false, picked: new Set(), mode: null, roll: null, openParts: new Set()};

	work (encounter) {
		return buildEncounter(encounter, {
			party: this.party,
			getCreature: ref => {
				const ent = this.books.creature(ref);
				return ent && creatureOf(ent);
			},
		});
	}

	restore (before) { return {...super.restore(before), log: keepHarmless(before.log, this.file.log)}; }

	get encounter () { return this.file; }
	get table () { return this.result; }

	fighter (id) { return this.table.fighters.find(it => it.id === id) ?? null; }
	/** The one that the DM looks at. */
	get shown () { return this.fighter(this.ui.shown) ?? this.table.current ?? this.table.fighters[0] ?? null; }

	/** Say what was done, with a way back as long as nothing else changes: turns go by fast. */
	offerUndo (txt, ...actions) {
		this.#offered = this.mark;
		toast(txt, ["Undo", () => this.undo()], ...actions);
	}
	#offered = null;
	endOffer () {
		if (!this.#offered || this.#offered === this.mark) return;
		this.#offered = null;
		hideToast();
	}

	/** Show one of them, or with null whose turn it is. */
	open (id) {
		Object.assign(this.ui, {shown: id, isOpen: true});
		this.show();
	}
}

const booksOf = ({fighters}) => [...new Set(fighters.filter(it => it.ref).map(it => it.ref.split("|")[1]))];

/** Open an encounter, with what it needs. Null if there is none. Without internet, a creature of a book that isn't on the device shows as missing. */
export async function pLoadEncounter (id, {isNew, books, pBooks, stores}) {
	const [known] = await Promise.all([stores.encounter.pLoad(id), pBooks]);
	const encounter = known ?? (isNew ? {...newEncounter(), id} : null);
	if (!encounter) return null;
	const [party] = await Promise.all([encounter.party && stores.party.pLoad(encounter.party), books.pLoadCreatures(booksOf(encounter)).catch(logError)]);
	return new EncounterSession(encounter, {books, store: stores.encounter, parties: stores.party, party: party || null});
}
