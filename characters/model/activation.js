import {withoutTags} from "./dice.js";

/** How a feature is used in play. The books only say it in the text, so it is read from there; players can correct it. */

export const ACTIVATIONS = [["action", "Action"], ["bonus", "Bonus action"], ["reaction", "Reaction"], ["other", "Free action"], ["passive", "Passive"]];

const SIGNS = [
	["bonus", /\b(?:as|use|using|take|takes|spend|with) (?:a|your|the same) bonus action|\bbonus action (?:to|on your turn)/i],
	["reaction", /\b(?:as|use|using|take|spend|with) (?:a|your) reaction/i],
	["action", /\b(?:as|use|using|take|spend) (?:an|your) action\b|\b(?:as|take|use) (?:a|the) magic action/i],
];

/** Something that is used now and then, without taking an action: "Once you use this, you must finish a long rest" */
const LIMITED = /\b(?:must finish|until you finish|before you can use) (?:a|it|this)\b|\byou can (?:expend|spend) (?:a|an|one|\d+|up to)\b/i;

const textOf = entries => withoutTags(JSON.stringify(entries ?? [])).replace(/\\"/g, "'");

/** Its id in ACTIVATIONS: what the text mentions first counts. Something with uses or a switch is never passive. */
export function activationOf ({entries, uses, isSwitch}) {
	const text = textOf(entries);
	const [first] = SIGNS.map(([id, sign]) => [id, text.search(sign)]).filter(([, at]) => at >= 0).sort((a, b) => a[1] - b[1]);
	return first?.[0] ?? (uses || isSwitch || LIMITED.test(text) ? "other" : "passive");
}
