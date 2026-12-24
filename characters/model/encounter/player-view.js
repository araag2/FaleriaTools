import {effectsOf, labelOf} from "./effects.js";

/**
 * What players see of a fight. Only this leaves the DM's device, so what is hidden isn't in it, nor anything that tells of it.
 * Only a number can be missing, as in "Goblin 1" and "Goblin 3": they are the ones that the DM says.
 *   {round, turn, fighters: [{id, side, name, picture, type, initiative, ac, hp, state, effects}]}
 *   `turn` is the id of whose turn it is. While a hidden one has its turn, it is still that of the last one they saw.
 *   `hp` is {left, max, temp}, or {share} from 0 to 1 for a bar without numbers, or null.
 *   `state` is a word for how it is, or "" if there is nothing to say.
 *   `effects` are {kind, sign, name, color, isHeld}, as the chips of the DM.
 */

/** How the hit points of the monsters show, and what else does. Of the characters, players see all but the tags. */
export const HP_STYLES = [["numbers", "Numbers"], ["bar", "Bar"], ["words", "Words"], ["none", "Nothing"]];
export const usualRules = () => ({hp: "words", names: true, ac: false, effects: true, tags: false});

const isMonster = ({hero}) => !hero;

/** What each of them is called for the players: a Map from id to name, without those they can't see. A number is only there if they see several of the same name. */
export function namesFor ({fighters}, {names}) {
	const seen = fighters.filter(it => !it.isHidden);
	const nameOf = it => isMonster(it) ? it.alias || (names ? it.base : it.side === "foe" ? "Enemy" : "Ally") : it.name;
	const groups = Map.groupBy(seen, nameOf);
	return new Map(seen.map(it => {
		const name = nameOf(it);
		const group = groups.get(name);
		if (group.length === 1 || !isMonster(it)) return [it.id, name];
		// The number that the DM sees, if it tells them apart. Otherwise the order in which they came
		const isClear = new Set(group.map(({nth}) => nth)).size === group.length;
		return [it.id, `${name} ${isClear ? it.nth : [...group].sort((a, b) => a.place - b.place).indexOf(it) + 1}`];
	}));
}

/** How hurt it looks: "Bloodied" from half of its hit points on. */
const lookOf = ({left, hp}) => left === hp ? "Unhurt" : left > hp / 2 ? "Hurt" : left > hp / 4 ? "Bloodied" : "Almost down";
function stateOf (it, {hp}) {
	if (it.isDown) return isMonster(it) ? "Down" : it.isDead ? "Dead" : it.isStable ? "Stable" : "Dying";
	return isMonster(it) && hp === "words" ? lookOf(it) : "";
}
const STEPS = 20;
function hpOf (it, {hp}) {
	if (!isMonster(it) || hp === "numbers") return {left: it.left, max: it.hp, temp: it.temp};
	// Not to the point, or it could be worked out from the damage
	return hp === "bar" ? {share: Math.ceil(it.left / it.hp * STEPS) / STEPS} : null;
}

/** Whose turn it is, among those they see, and the round. At the start of a round, that can still be the last one of the round before. */
function turnOf ({turns, current}, round, names) {
	const i = turns.indexOf(current);
	const last = list => list.findLast(it => names.has(it.id))?.id ?? null;
	const now = last(turns.slice(0, i + 1));
	return now || round === 1 ? {turn: now, round} : {turn: last(turns), round: round - 1};
}

/** The view of an encounter, or null until the fight starts: nobody should see what the DM still prepares. `rules` is what the DM lets them see. */
export function viewFor (encounter, table, rules) {
	if (!encounter.combat) return null;
	const names = namesFor(table, rules);
	const shows = (it, {kind}) => kind === "tag" ? rules.tags : rules.effects || !isMonster(it);
	return {
		...turnOf(table, encounter.combat.round, names),
		fighters: table.fighters.filter(it => names.has(it.id)).map(it => {
			// The picture would tell what it is
			const isKnown = isMonster(it) && rules.names && !it.alias;
			return {
				id: it.id,
				side: it.side,
				name: names.get(it.id),
				picture: (isKnown && it.picture) || null,
				type: (isKnown && it.type) || null,
				initiative: it.initiative,
				ac: isMonster(it) && rules.ac ? it.ac : null,
				hp: hpOf(it, rules),
				state: stateOf(it, rules),
				effects: effectsOf(encounter, it.id).filter(one => shows(it, one)).map(one => ({kind: one.kind, sign: one.kind === "condition" ? one.name : "", name: labelOf(one), color: one.color, isHeld: one.isConcentration && one.from === it.id})),
			};
		}),
	};
}

/* ----- On the other side ----- */

const MOST = 200;
const readText = (val, length = 80) => typeof val === "string" ? val.slice(0, length) : "";
const readNumber = val => Number.isFinite(val) ? val : null;
const readList = val => Array.isArray(val) ? val.slice(0, MOST).filter(it => it && typeof it === "object") : [];
function readHp (hp) {
	if (!hp || typeof hp !== "object") return null;
	if (Number.isFinite(hp.share)) return {share: Math.min(1, Math.max(0, hp.share))};
	return Number.isFinite(hp.left) && Number.isFinite(hp.max) ? {left: hp.left, max: hp.max, temp: readNumber(hp.temp) ?? 0} : null;
}
/** A view that came from another device. That can be anyone's, so only what belongs in it is taken, and `isPicture` says which addresses are fine. */
export function readView (json, isPicture) {
	if (!json || typeof json !== "object") return null;
	return {
		round: readNumber(json.round) ?? 1,
		turn: readText(json.turn) || null,
		fighters: readList(json.fighters).map(it => ({
			id: readText(it.id),
			side: ["party", "ally"].includes(it.side) ? it.side : "foe",
			name: readText(it.name),
			picture: typeof it.picture === "string" && isPicture(it.picture) ? it.picture : null,
			type: readText(it.type) || null,
			initiative: readNumber(it.initiative),
			ac: readNumber(it.ac),
			hp: readHp(it.hp),
			state: readText(it.state),
			effects: readList(it.effects).map(one => ({kind: ["condition", "tag"].includes(one.kind) ? one.kind : "effect", sign: readText(one.sign), name: readText(one.name), color: readText(one.color), isHeld: !!one.isHeld})),
		})),
	};
}
