import {REACTION, toggleReaction} from "../model/encounter/uses.js";
import {colored, symbol} from "../../tools/shared/symbols.js";
import {h} from "../../tools/shared/dom.js";

/** The one reaction that everyone has until their next turn: a click says that it is used. */

export const hasReacted = ({used}) => !!used[REACTION];
export const react = (session, fighter) => session.change(it => toggleReaction(it, session.table, fighter));

/** `find` gives the fighter as it is at the click. Without a `label`, there is only the mark. */
export const reactionButton = (session, {isUsed, find, key, label = null, title = ""}) => colored(h("button", {
	"type": "button",
	"class": `reaction ${isUsed ? "is-used" : ""}`,
	"ariaPressed": `${isUsed}`,
	"ariaLabel": "Reaction used",
	"title": `${isUsed ? "Its reaction is used, until its next turn" : "It still has its reaction. Click once it is used"}${title}`,
	"data-key": `${key}/reaction`,
	"onclick": () => react(session, find()),
}, h("span", {class: "reaction-mark"}, symbol("use", "reaction")), label), "use", "reaction");
