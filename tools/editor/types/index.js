import {makeType} from "./base.js";
import {creature} from "./creature.js";

/** Every type of entry, in the order they are listed. A type without a form of its own yet is edited as JSON. */
const TYPES = [
	makeType({prop: "spell", label: "Spell", plural: "Spells"}),
	makeType({prop: "item", label: "Item", plural: "Items"}),
	makeType({prop: "itemProperty", label: "Item property", plural: "Item properties"}),
	creature,
	makeType({prop: "feat", label: "Feat", plural: "Feats"}),
	makeType({prop: "background", label: "Background", plural: "Backgrounds"}),
	makeType({prop: "race", label: "Race", plural: "Races"}),
	makeType({prop: "subrace", label: "Subrace", plural: "Subraces"}),
	makeType({prop: "class", label: "Class", plural: "Classes"}),
	makeType({prop: "subclass", label: "Subclass", plural: "Subclasses"}),
	makeType({prop: "classFeature", label: "Class feature", plural: "Class features"}),
	makeType({prop: "subclassFeature", label: "Subclass feature", plural: "Subclass features"}),
	makeType({prop: "optionalfeature", label: "Optional feature", plural: "Optional features"}),
	makeType({prop: "condition", label: "Condition", plural: "Conditions"}),
	makeType({prop: "disease", label: "Disease", plural: "Diseases"}),
	makeType({prop: "reward", label: "Supernatural gift", plural: "Supernatural gifts"}),
	makeType({prop: "deity", label: "Deity", plural: "Deities"}),
	makeType({prop: "variantrule", label: "Rule", plural: "Rules"}),
	makeType({prop: "trap", label: "Trap", plural: "Traps"}),
	makeType({prop: "hazard", label: "Hazard", plural: "Hazards"}),
	makeType({prop: "object", label: "Object", plural: "Objects"}),
];
const BY_PROP = Object.fromEntries(TYPES.map(it => [it.prop, it]));

export const allTypes = () => TYPES;
export const getType = prop => BY_PROP[prop] ??= makeType({prop, label: prop, plural: prop});
export const compareTypes = (a, b) => orderOf(a) - orderOf(b) || a.localeCompare(b);
const orderOf = prop => (TYPES.findIndex(it => it.prop === prop) + 1) || Infinity;
