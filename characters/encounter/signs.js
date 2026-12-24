import {colored, symbol} from "../../tools/shared/symbols.js";
import {ABILITY_NAMES} from "../model/rules.js";
import {glyph} from "../view.js";
import {h} from "../../tools/shared/dom.js";
import {schoolOf} from "../texts.js";

/** The icons in front of what a creature can do, so that the DM finds its bite without reading. */

const drawSign = (sign, kind, name) => colored(h("span", {class: "act-sign"}, sign), kind, name);

/** By name, as the books don't say what an attack is made with. The first one that fits counts. */
const NAMED = [
	["swords", /multiattack/],
	["tooth", /\b(bite|beak|fangs?|maw|gore|jaws)\b/],
	["claw-marks", /\b(claws?|talons?|rend|rake|pincers?)\b/],
	["bow-arrow", /bow\b|\b(arrow|dart|sling|javelin|blowgun)/],
	["dagger", /\b(dagger|knife|stiletto)/],
	["axe", /axe\b|\bhalberd/],
	["mace", /\b(mace|club|greatclub|morningstar|flail)\b/],
	["hammer", /hammer|\bmaul\b/],
	["staff", /staff\b/],
	["scythe", /\b(scythe|sickle)/],
	["hand-fist", /\b(slam|fists?|punch|pummel|unarmed|hoof|hooves)\b/],
	["sword", /sword\b|\b(scimitar|rapier|blade|spear|pike|glaive|lance|trident)/],
	["shield-halved", /\b(parry|shield|block)\b/],
	["eye", /\b(gaze|glare|eye)\b/],
	["location-arrow", /\b(teleport|misty step|fey step|move)\b/],
];

/** Of one of its `parts`: by its name, or else by its damage or save. */
export function signOf ({damage, save}, name) {
	const type = damage?.find(it => it.type)?.type;
	const [named] = NAMED.find(([, test]) => test.test(name.toLowerCase())) ?? [];
	if (type) return drawSign(named ? glyph(named) : symbol("damage", type), "damage", type);
	if (save) return drawSign(named ? glyph(named) : symbol("ability", ABILITY_NAMES[save.ability]), "ability", ABILITY_NAMES[save.ability]);
	return drawSign(glyph(named ?? "sparkles"));
}

export const signOfSpell = ent => drawSign(symbol("school", schoolOf(ent)), "school", schoolOf(ent));
