import {makeType} from "./base.js";

const CLASS_LISTS = "data/generated/gendata-spell-source-lookup.json";

/** An official spell's class lists. The site keeps them in one generated file, by class and by subclass. */
function getClasses ({class: lists, classVariant: variants, subclass: subclasses}) {
	const out = {};
	for (const [key, bySource] of [["fromClassList", lists], ["fromClassListVariant", variants]]) {
		for (const [source, byName] of Object.entries(bySource ?? {})) {
			for (const [name, info] of Object.entries(byName)) {
				const definedIn = info.definedInSource ? [info.definedInSource] : info.definedInSources ?? (info === true ? [null] : []);
				for (const definedInSource of definedIn) (out[key] ??= []).push({name, source, ...(definedInSource ? {definedInSource} : {})});
			}
		}
	}
	for (const [classSource, byClass] of Object.entries(subclasses ?? {})) {
		for (const [className, bySource] of Object.entries(byClass)) {
			for (const [source, byShortName] of Object.entries(bySource)) {
				for (const [shortName, {name = shortName, subSubclasses = [null]}] of Object.entries(byShortName)) {
					for (const subSubclass of subSubclasses) (out.fromSubclass ??= []).push({class: {name: className, source: classSource}, subclass: {name, shortName, source, ...(subSubclass ? {subSubclass} : {})}});
				}
			}
		}
	}
	return out;
}

const levelOf = ({level}) => level == null ? "" : level === 0 ? "Cantrip" : `Level ${level}`;

export const spell = makeType({
	prop: "spell",
	label: "Spell",
	plural: "Spells",
	index: "data/spells/index.json",
	info: levelOf,
	pComplete: async (ent, pRead) => {
		const lists = (await pRead(CLASS_LISTS))[ent.source.toLowerCase()]?.[ent.name.toLowerCase()];
		if (lists && !ent.classes) ent.classes = getClasses(lists);
	},
});
