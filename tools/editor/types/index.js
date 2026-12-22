import {makeType} from "./base.js";
import {creature} from "./creature.js";
import {spell} from "./spell.js";

const CLASS_INDEX = "data/class/index.json";
const rarity = ent => ent.rarity && ent.rarity !== "none" ? ent.rarity : "";

/** Every type of entry, in the order they are listed. A type without a form of its own yet is edited as JSON. */
const TYPES = [
	spell,
	makeType({prop: "item", label: "Item", plural: "Items", files: ["data/items.json"], info: rarity}),
	makeType({prop: "baseitem", label: "Mundane item", plural: "Mundane items", files: ["data/items-base.json"], fluffProp: "item"}),
	makeType({prop: "itemGroup", label: "Item group", plural: "Item groups", files: ["data/items.json"], fluffProp: "item", info: rarity}),
	makeType({prop: "itemProperty", label: "Item property", plural: "Item properties", canLink: false}),
	creature,
	makeType({prop: "feat", label: "Feat", plural: "Feats", files: ["data/feats.json"]}),
	makeType({prop: "background", label: "Background", plural: "Backgrounds", files: ["data/backgrounds.json"]}),
	makeType({prop: "race", label: "Race", plural: "Races", files: ["data/races.json"]}),
	makeType({prop: "subrace", label: "Subrace", plural: "Subraces", files: ["data/races.json"], canLink: false, info: ent => ent.raceName ?? ""}),
	makeType({prop: "class", label: "Class", plural: "Classes", index: CLASS_INDEX, hasParts: true}),
	makeType({prop: "subclass", label: "Subclass", plural: "Subclasses", index: CLASS_INDEX, canLink: false, hasParts: true, info: ent => ent.className ?? ""}),
	makeType({prop: "classFeature", label: "Class feature", plural: "Class features", canLink: false}),
	makeType({prop: "subclassFeature", label: "Subclass feature", plural: "Subclass features", canLink: false}),
	makeType({prop: "optionalfeature", label: "Optional feature", plural: "Optional features", files: ["data/optionalfeatures.json"]}),
	makeType({prop: "condition", label: "Condition", plural: "Conditions", files: ["data/conditionsdiseases.json"]}),
	makeType({prop: "status", label: "Status", plural: "Statuses", files: ["data/conditionsdiseases.json"]}),
	makeType({prop: "disease", label: "Disease", plural: "Diseases", files: ["data/conditionsdiseases.json"]}),
	makeType({prop: "reward", label: "Supernatural gift", plural: "Supernatural gifts", files: ["data/rewards.json"]}),
	makeType({prop: "deity", label: "Deity", plural: "Deities", files: ["data/deities.json"], canLink: false, info: ent => ent.pantheon ?? ""}),
	makeType({prop: "variantrule", label: "Rule", plural: "Rules", files: ["data/variantrules.json"]}),
	makeType({prop: "action", label: "Action", plural: "Actions", files: ["data/actions.json"]}),
	makeType({prop: "skill", label: "Skill", plural: "Skills", files: ["data/skills.json"]}),
	makeType({prop: "sense", label: "Sense", plural: "Senses", files: ["data/senses.json"]}),
	makeType({prop: "language", label: "Language", plural: "Languages", files: ["data/languages.json"]}),
	makeType({prop: "trap", label: "Trap", plural: "Traps", files: ["data/trapshazards.json"]}),
	makeType({prop: "hazard", label: "Hazard", plural: "Hazards", files: ["data/trapshazards.json"]}),
	makeType({prop: "object", label: "Object", plural: "Objects", files: ["data/objects.json"]}),
	makeType({prop: "vehicle", label: "Vehicle", plural: "Vehicles", files: ["data/vehicles.json"]}),
];
const BY_PROP = Object.fromEntries(TYPES.map(it => [it.prop, it]));

export const allTypes = () => TYPES;
export const getType = prop => BY_PROP[prop] ??= makeType({prop, label: prop, plural: prop});
export const compareTypes = (a, b) => orderOf(a) - orderOf(b) || a.localeCompare(b);
const orderOf = prop => (TYPES.findIndex(it => it.prop === prop) + 1) || Infinity;
