import {ratingOf, typeOf} from "./creatures.js";

/** Taking the form of a beast. It is one of `state.summons`, with `isForm` and without members: its hit points are the character's own. */
export const formOf = ({state}) => state.summons.find(it => it.isForm) ?? null;

/** "40 ft., fly 60 ft. (hover)" as {walk: 40, fly: 60} */
export function speedsOf (txt) {
	const out = {};
	for (const [, kind, feet] of `${txt}`.matchAll(/(?:(fly|swim|climb|burrow)\s+)?(\d+)\s*ft/gi)) out[kind?.toLowerCase() ?? "walk"] ??= Number(feet);
	return out;
}

/** What the character can turn into with a feature: {rating, canFly, temporary, hours, ac}. `more` are the features that make it better, and `read(formula, feature)` works a formula out. */
export function readForm (feature, more, read) {
	const {canFly = false, ...form} = feature.form;
	const best = key => Math.max(0, ...[{...feature, form}, ...more.map(it => ({...it, form: it.formMore}))].filter(it => it.form[key] !== undefined).map(it => read(it.form[key], it)));
	return {canFly, ...Object.fromEntries(["rating", "temporary", "hours", "ac"].map(key => [key, best(key)]))};
}
/** Whether it can be this creature of the books. */
export const canBecome = ({rating, canFly}, ent) => typeOf(ent) === "beast" && !ent.type.swarmSize && ratingOf(ent) <= rating && (canFly || !ent.speed?.fly);
