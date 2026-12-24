/**
 * How hard a fight is by the rules of 2014: the experience points of the monsters, times a number that grows with how many there are, against what the characters can take by their level.
 * Minions aren't counted, as the books have none.
 */

const LEVELS = {
	easy: [25, 50, 75, 125, 250, 300, 350, 450, 550, 600, 800, 1000, 1100, 1250, 1400, 1600, 2000, 2100, 2400, 2800],
	medium: [50, 100, 150, 250, 500, 600, 750, 900, 1100, 1200, 1600, 2000, 2200, 2500, 2800, 3200, 3900, 4100, 4900, 5700],
	hard: [75, 150, 225, 375, 750, 900, 1100, 1400, 1600, 1900, 2400, 3000, 3400, 3800, 4300, 4800, 5900, 6300, 7300, 8500],
	deadly: [100, 200, 400, 500, 1100, 1400, 1700, 2100, 2400, 2800, 3600, 4500, 5100, 5700, 6400, 7200, 8800, 9500, 10900, 12700],
};
export const DIFFICULTIES = [["trivial", "Trivial"], ["easy", "Easy"], ["medium", "Medium"], ["hard", "Hard"], ["deadly", "Deadly"]];

/** [so many monsters, times that]. A small party is a step further, and a large one a step back. */
const TIMES = [[0, 0.5], [1, 1], [2, 1.5], [3, 2], [7, 2.5], [11, 3], [15, 4], [Infinity, 5]];
const SMALL_PARTY = 3;
const LARGE_PARTY = 6;
function timesFor (monsters, heroes) {
	const step = TIMES.findLastIndex(([count]) => monsters >= count);
	return TIMES[step + (heroes < SMALL_PARTY ? 1 : heroes >= LARGE_PARTY ? -1 : 0)][1];
}

/** {id, xp, times, budget, heroes, monsters, left}, or null without a party or monsters: `xp` is without `times`, `budget` what is easy and so on for the party, and `left` are those that aren't counted. */
export function difficultyOf (fighters) {
	const heroes = fighters.filter(it => it.hero);
	const foes = fighters.filter(it => it.side === "foe");
	const counted = foes.filter(it => it.xp != null && !it.isMinion);
	if (!heroes.length || !counted.length) return null;
	const budget = Object.fromEntries(Object.entries(LEVELS).map(([id, xp]) => [id, heroes.reduce((all, {level}) => all + xp[Math.max(1, Math.min(20, level)) - 1], 0)]));
	const xp = counted.reduce((all, it) => all + it.xp, 0);
	const times = timesFor(counted.length, heroes.length);
	return {
		id: DIFFICULTIES.findLast(([id]) => xp * times >= (budget[id] ?? 0))[0],
		xp,
		times,
		budget,
		heroes: heroes.length,
		monsters: counted.length,
		left: foes.filter(it => !counted.includes(it)),
	};
}
