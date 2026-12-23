import {drawToken} from "../creature.js";
import {portrait} from "../view.js";

/** The pictures of the fighters. They stay the same elements, one for each `place` on the page, so that they don't load again with each change. */
const TOKENS = new Map();

export function tokenOf ({id, name, picture, type}, place) {
	const key = [id, name, picture, place].join("/");
	if (!TOKENS.has(key)) TOKENS.set(key, drawToken({name, picture, type}, portrait(null, name)));
	return TOKENS.get(key);
}
