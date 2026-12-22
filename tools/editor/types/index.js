import {CLASS_PARTS, SUBCLASS_PARTS} from "./features.js";
import {action, background, condition, deity, disease, feat, hazard, language, object, optionalFeature, reward, rule, sense, skill, status, trap} from "./simple.js";
import {baseItem, item, itemGroup, itemProperty} from "./item.js";
import {cls, subclass} from "./classes.js";
import {race, subrace} from "./races.js";
import {creature} from "./creature.js";
import {makeType} from "./base.js";
import {spell} from "./spell.js";

/** Every type of entry, in the order they are listed. A type without a form is edited as JSON. */
const TYPES = [
	spell,
	item,
	baseItem,
	itemGroup,
	itemProperty,
	creature,
	cls,
	subclass,
	race,
	subrace,
	feat,
	background,
	optionalFeature,
	reward,
	deity,
	language,
	condition,
	status,
	disease,
	rule,
	action,
	skill,
	sense,
	trap,
	hazard,
	object,
	makeType({prop: "vehicle", label: "Vehicle", plural: "Vehicles", files: ["data/vehicles.json"]}),
	// Features are edited with their class. These are only listed if they belong to one that isn't in the book.
	makeType({prop: CLASS_PARTS.prop, label: "Class feature", plural: "Class features", canLink: false, info: ent => ent.className ?? "", uniqueKeys: {}}),
	makeType({prop: SUBCLASS_PARTS.prop, label: "Subclass feature", plural: "Subclass features", canLink: false, info: ent => ent.subclassShortName ?? "", uniqueKeys: {}}),
];
const BY_PROP = Object.fromEntries(TYPES.map(it => [it.prop, it]));

export const allTypes = () => TYPES;
export const getType = prop => BY_PROP[prop] ??= makeType({prop, label: prop, plural: prop});

/** The type that entries of this one belong to: "class" for its features. */
export const getOwnerType = prop => TYPES.find(it => it.parts?.prop === prop);

const orderOf = prop => (TYPES.findIndex(it => it.prop === prop) + 1) || Infinity;
export const compareTypes = (a, b) => orderOf(a) - orderOf(b) || a.localeCompare(b);
