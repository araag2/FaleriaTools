import {drawAbout} from "./about.js";
import {drawBackground, drawRace, drawStart} from "./entity.js";
import {drawClass} from "./class.js";
import {drawEquipment} from "./equipment.js";
import {drawSpells} from "./spells.js";
import {drawStats} from "./stats.js";

/**
 * The steps of the creator. `id` is also the `step` of the choices and warnings that belong to it.
 *   isOpen(session)   whether the main thing of the step is still to be picked
 *   isShown(session)  whether the character has this step at all
 */
const STEPS = [
	{id: "start", label: "Start", title: "Where does the story start?", draw: drawStart},
	{id: "race", label: "Mortal type", title: "Mortal type", draw: drawRace, isOpen: ({character}) => !character.race},
	{id: "class", label: "Class", draw: drawClass, isShown: ({character}) => !!character.levels.length, isOpen: ({character}) => character.levels.some(it => !it.class)},
	{id: "stats", label: "Stats", hint: "The same for every mortal type and background: spread the points, then add your bonus to any stats.", draw: drawStats},
	{id: "background", label: "Background", draw: drawBackground, isOpen: ({character}) => !character.background},
	{id: "spells", label: "Spells", draw: drawSpells, isShown: ({sheet}) => sheet.choices.some(it => it.step === "spells")},
	{id: "equipment", label: "Equipment", draw: drawEquipment},
	{id: "about", label: "About", title: "About the character", hint: "All of this is optional.", draw: drawAbout},
];

export const stepsFor = session => STEPS.filter(it => it.isShown?.(session) ?? true);

/** How many things are left to choose in a step. */
export const openCount = (step, session) => (step.isOpen?.(session) ? 1 : 0)
	+ session.sheet.choices.filter(it => it.step === step.id && it.missing).length
	+ session.sheet.warnings.filter(it => it.step === step.id && it.isOpen).length;
