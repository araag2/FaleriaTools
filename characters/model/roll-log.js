/** The last rolls of a player, the newest first: {label, type, total, rolls, plus, isBest, isWorst, at}. */

export const MAX_ROLLS = 50;

/** Add a roll. With `isAgain`, it is the last one in another way, such as with advantage, and takes its place. */
export const keepRoll = (all, roll, {isAgain = false} = {}) => [isAgain && all.length ? {...roll, at: all[0].at} : roll, ...all.slice(isAgain ? 1 : 0)].slice(0, MAX_ROLLS);
