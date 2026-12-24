import {Session} from "../session.js";
import {buildEncounter} from "../model/encounter/build.js";
import {describeCreature} from "../texts.js";
import {hideToast, logError} from "../../tools/shared/dom.js";
import {layout} from "./layout.js";
import {keepHarmless} from "../model/encounter/log.js";
import {newEncounter} from "../model/encounter/encounter.js";
import {readCreature} from "../model/creatures.js";
import {readLair} from "../model/encounter/lair.js";
import {withChanges} from "../model/encounter/monster.js";

/** The encounter that is open. */

export const LAIR = "lair";

/** Creatures as the books have them, or as the DM changed them, read once. The picture stays that of the original. */
const CREATURES = new WeakMap();
function creatureOf (books, ent, changes) {
	const key = Object.keys(changes).length ? changes : ent;
	if (!CREATURES.has(key)) {
		const now = withChanges(ent, changes);
		CREATURES.set(key, {...readCreature(now), ...describeCreature(now), ent: now, lair: readLair(books.groupOf(ent))});
	}
	return CREATURES.get(key);
}

/**
 * It needs the `books`, with the creatures of the encounter loaded, its `party` or null, and `parties` and `characters`, where those are saved.
 * In `ui`, the page remembers:
 *   shown      the id of the fighter that the DM looks at, or null for the first monster. It stays when turns go by. `isOpen` is whether a phone shows it
 *   picked     the ids of those that get the same damage or healing. While `isPickingMore`, a click adds others, which a mouse does with Ctrl
 *   mode       "Advantage" or "Disadvantage" for the next roll
 *   roll       the last roll: see result.js
 *   openParts  what the DM opened or closed the text of
 *   marked     the id of a part to point at, once, or LAIR for all of what the lair does
 *   kept       the id of the last one that was shown without being pinned
 *   editing    {id, isAll} of the monster that the DM changes: see edit.js
 *   rounds     Map with the rounds of the log that the DM folded or unfolded: see log.js
 */
export class EncounterSession extends Session {
	ui = {shown: null, isOpen: false, picked: new Set(), isPickingMore: false, mode: null, roll: null, openParts: new Set(), editing: null, rounds: new Map()};

	work (encounter) {
		return buildEncounter(encounter, {
			party: this.party,
			getCreature: fighter => {
				const ent = this.entryOf(fighter);
				return ent && creatureOf(this.books, ent, fighter.changes);
			},
		});
	}

	/** The entry of the books that a fighter of the encounter has, or the one that the DM made, without the changes. */
	entryOf ({ref, own}) { return own ?? this.books.creature(ref); }

	restore (before) { return {...super.restore(before), log: keepHarmless(before.log, this.file.log)}; }

	get encounter () { return this.file; }
	get table () { return this.result; }

	/** One of them, also if it is in reserve, or a lair. */
	fighter (id) { return [...this.table.turns, ...this.table.reserve].find(it => it.id === id) ?? null; }
	/** The one that the DM looks at. */
	get shown () {
		const {fighters, everyone} = this.table;
		return this.fighter(this.ui.shown) ?? everyone.find(it => !it.hero) ?? fighters[0] ?? null;
	}

	/** The way back is there as long as nothing else changes: turns go by fast. */
	offerUndo (text, ...actions) {
		this.#offered = this.mark;
		super.offerUndo(text, ...actions);
	}
	#offered = null;
	endOffer () {
		if (!this.#offered || this.#offered === this.mark) return;
		this.#offered = null;
		hideToast();
	}

	/** Back to the list, on a phone. */
	close () {
		this.ui.isOpen = false;
		this.show();
	}
	/** Show one of them. The lair is in the stat block of who lives there. */
	open (id) {
		const {of} = this.fighter(id) ?? {};
		if (of) {
			this.ui.marked = LAIR;
			id = of;
		}
		if (this.ui.editing?.id !== id) this.ui.editing = null;
		Object.assign(this.ui, {shown: id, isOpen: true});
		this.show();
	}
}

const booksOf = ({fighters}) => [...new Set(fighters.filter(it => it.ref).map(it => it.ref.split("|")[1]))];

/** Open an encounter, with what it needs. Null if there is none. Without internet, a creature of a book that isn't on the device shows as missing. */
export async function pLoadEncounter (id, {isNew, books, pBooks, stores}) {
	const [known] = await Promise.all([stores.encounter.pLoad(id), pBooks]);
	const encounter = known ?? (isNew ? {...newEncounter(), id, folder: layout.folder ?? ""} : null);
	if (!encounter) return null;
	const [party] = await Promise.all([encounter.party && stores.party.pLoad(encounter.party), books.pLoadCreatures(booksOf(encounter)).catch(logError), books.pLoad("legendaryGroup").catch(logError)]);
	return new EncounterSession(encounter, {books, store: stores.encounter, parties: stores.party, characters: stores.character, party: party || null});
}
