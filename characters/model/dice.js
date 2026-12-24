/** Dice: "2d6 + 3", also as the books write it: "{@dice 1d6 + 4}". */

const PART = /([+\-−]?)\s*(?:(\d*)d(\d+)|(\d+))/g;

/** A text of the books with only the words of its links: "{@dice 1d6 + 4}" is "1d6 + 4". */
export const withoutTags = txt => `${txt}`.replace(/\{@\w+ ([^|}]*)[^}]*\}/g, "$1");

/** {dice: [{count, faces, sign}], plus} */
export function readDice (txt) {
	const out = {dice: [], plus: 0};
	for (const [, sign, count, faces, number] of withoutTags(txt).matchAll(PART)) {
		const by = sign && sign !== "+" ? -1 : 1;
		if (faces) out.dice.push({count: Number(count || 1), faces: Number(faces), sign: by});
		else out.plus += by * Number(number);
	}
	return out;
}

/** The dice of a feature as text: {count: 2, faces: 8, plus: 3} is "2d8 + 3". With an `amount`, as many times: what goes with one point, for all that are spent. */
export function writeDice ({count, faces, plus}, amount = 1) {
	const dice = count * faces ? `${count * amount}d${faces}` : "";
	const more = plus * amount;
	return !dice ? `${Math.max(0, more)}` : more ? `${dice} ${more < 0 ? "−" : "+"} ${Math.abs(more)}` : dice;
}

/** "1d8 + 4 + 3" as "1d8 + 7" */
export function shortDice (txt) {
	const {dice, plus} = readDice(txt);
	const all = dice.map(({count, faces, sign}, i) => `${sign < 0 ? "- " : i ? "+ " : ""}${count}d${faces}`);
	return [...all, plus && (all.length ? `${plus < 0 ? "-" : "+"} ${Math.abs(plus)}` : `${plus}`)].filter(Boolean).join(" ") || "0";
}

/** The same dice, a number of times: "1d4 + 1" three times is "3d4 + 3". */
export function repeatDice (txt, times) {
	const {dice, plus} = readDice(txt);
	return shortDice([...dice.map(({count, faces, sign}) => `${sign < 0 ? "-" : "+"} ${count * times}d${faces}`), `${plus < 0 ? "-" : "+"} ${Math.abs(plus * times)}`].join(" "));
}

/** Roll them: {total, rolls: [{faces, value}], plus}. With `isCritical`, every die is rolled twice. `random` gives a number from 0 up to 1. */
export function rollDice (txt, {isCritical = false, random = Math.random} = {}) {
	const {dice, plus} = readDice(txt);
	const rolls = dice.flatMap(({count, faces, sign}) => Array.from({length: count * (isCritical ? 2 : 1)}, () => ({faces, value: sign * (1 + Math.floor(random() * faces))})));
	return {total: rolls.reduce((sum, it) => sum + it.value, plus), rolls, plus};
}

export const rollD20 = (random = Math.random) => ({faces: 20, value: 1 + Math.floor(random() * 20)});
/** The d20 that counts: the higher one with advantage, the lower one with disadvantage. */
export const keptOf = (dice, mode) => dice.reduce((best, it) => (mode === "Disadvantage" ? it.value < best.value : it.value > best.value) ? it : best);

const sumOf = dice => dice.reduce((sum, it) => sum + it.value, 0);
/**
 * Any dice with advantage or disadvantage, as rollDice gives them: rolled twice, and those that don't count are `isDropped`.
 * With a d20 among them, that is only about the d20: "1d20 + 1d4". Otherwise, it is about all of them together.
 */
export function rollTwice (txt, mode, {random = Math.random} = {}) {
	const {rolls, plus} = rollDice(txt, {random});
	const {rolls: others} = rollDice(txt, {random});
	const drop = (dice, isDropped) => isDropped ? dice.map(it => ({...it, isDropped})) : dice;
	const isWorse = (a, b) => keptOf([{value: a}, {value: b}], mode).value !== a;
	const all = rolls.some(it => it.faces === 20)
		? rolls.flatMap((it, i) => it.faces === 20 ? [...drop([it], isWorse(it.value, others[i].value)), ...drop([others[i]], !isWorse(it.value, others[i].value))] : [it])
		: [...drop(rolls, isWorse(sumOf(rolls), sumOf(others))), ...drop(others, !isWorse(sumOf(rolls), sumOf(others)))];
	return {total: sumOf(all.filter(it => !it.isDropped)) + plus, rolls: all, plus};
}
