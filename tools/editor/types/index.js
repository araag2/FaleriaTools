import {CLASS_PARTS, SUBCLASS_PARTS} from "./features.js";
import {action, background, condition, deity, disease, feat, hazard, language, object, optionalFeature, reward, rule, sense, skill, status, trap} from "./simple.js";
import {baseItem, item, itemGroup, itemProperty, itemTemplate} from "./item.js";
import {cls, subclass} from "./classes.js";
import {race, subrace} from "./races.js";
import {creature} from "./creature.js";
import {makeType} from "./base.js";
import {spell} from "./spell.js";

/** A type without a form, which is edited as JSON. */
const noForm = (prop, label, plural, opts) => makeType({prop, label, plural, ...opts});
const FEATURE = {canLink: false, uniqueKeys: {}, infoLabel: "Class"};

/** Every type of entry, in the order they are listed. */
const TYPES = [
	spell,
	item,
	baseItem,
	itemTemplate,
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
	noForm("vehicle", "Vehicle", "Vehicles", {files: ["data/vehicles.json"]}),
	noForm("vehicleUpgrade", "Vehicle upgrade", "Vehicle upgrades", {files: ["data/vehicles.json"]}),
	noForm("facility", "Bastion facility", "Bastion facilities", {files: ["data/bastions.json"], info: ent => ent.level ? `level ${ent.level}` : "", infoLabel: "Level"}),
	noForm("charoption", "Character option", "Character options", {files: ["data/charcreationoptions.json"]}),
	noForm("psionic", "Psionic", "Psionics", {files: ["data/psionics.json"]}),
	noForm("cult", "Cult", "Cults", {files: ["data/cultsboons.json"], info: ent => ent.type ?? ""}),
	noForm("boon", "Demonic boon", "Demonic boons", {files: ["data/cultsboons.json"], info: ent => ent.type ?? ""}),
	noForm("deck", "Deck", "Decks", {files: ["data/decks.json"]}),
	noForm("table", "Table", "Tables", {files: ["data/tables.json"]}),
	noForm("recipe", "Recipe", "Recipes", {files: ["data/recipes.json"], info: ent => ent.type ?? ""}),
	noForm("crochetPattern", "Crochet pattern", "Crochet patterns", {files: ["data/homecrafts.json"]}),
	// Features are edited with their class. These are only listed if they belong to one that isn't in the book.
	noForm(CLASS_PARTS.prop, "Class feature", "Class features", {...FEATURE, info: ent => ent.className ?? "", hideKeys: ["className", "classSource", "level"]}),
	noForm(SUBCLASS_PARTS.prop, "Subclass feature", "Subclass features", {...FEATURE, info: ent => ent.subclassShortName ?? "", hideKeys: ["className", "classSource", "subclassShortName", "subclassSource", "level"]}),
];
const BY_PROP = Object.fromEntries(TYPES.map(it => [it.prop, it]));

export const allTypes = () => TYPES;
export const getType = prop => BY_PROP[prop] ??= makeType({prop, label: prop, plural: prop});

/** The type that an entry from elsewhere looks like, if any. */
export const guessType = ent => TYPES.find(it => it.isLike(ent));

/** The type that entries of this one belong to: "class" for its features. */
export const getOwnerType = prop => TYPES.find(it => it.parts?.prop === prop);

const orderOf = prop => (TYPES.findIndex(it => it.prop === prop) + 1) || Infinity;
export const compareTypes = (a, b) => orderOf(a) - orderOf(b) || a.localeCompare(b);
