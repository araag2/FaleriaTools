import {h, pAsk, pTell} from "../tools/shared/dom.js";
import {deviceNote} from "./install.js";
import {isForDm} from "./encounter/layout.js";
import {segments} from "./view.js";
import {themeButton} from "../tools/shared/theme.js";

/** What the first screens share: the list of characters, and that of encounters. */

const DAY = 24 * 60 * 60 * 1000;
export function ago (time) {
	const days = Math.floor((new Date().setHours(0, 0, 0, 0) - new Date(time).setHours(0, 0, 0, 0)) / DAY);
	return days <= 0 ? "today" : days === 1 ? "yesterday" : days < 30 ? `${days} days ago` : new Date(time).toLocaleDateString();
}
export const savedNote = ({changed, exported}) => `Changed ${ago(changed)} · ${exported ? `Exported ${ago(exported)}` : "Never exported"}`;

/** The page: `kind` is "character" or "encounter", `buttons` are next to the title, and `content` is what is below it. Players only see the one with the characters. */
export const drawHome = ({kind, title, about, buttons, content, go, ...props}) => h("main", {class: "home", ...props},
	isForDm() && h("nav", {class: "home-kinds"}, segments([["character", "Characters"], ["encounter", "Encounters"]], kind, to => go(to === "encounter" && "encounters"))),
	h("header", {class: "home-head"},
		h("div", {}, h("h1", {}, title), h("p", {class: "hint"}, about)),
		h("div", {class: "buttons"}, themeButton(), buttons),
	),
	content,
	deviceNote(),
);
export const drawNone = (txt, button) => h("div", {class: "home-empty"}, h("p", {}, txt), button);

/** Put a file of the user in the store. Gives its record, or null if the user thought better of it. */
async function pImport (store, file, {kind, one}) {
	const read = await store.pReadFile(file);
	const known = await store.pGet(read.id);
	const answer = known ? await pAsk({title: `You already have this ${one}`, text: `Replace "${known[kind].name || `Unnamed ${one}`}" with the one from the file, or keep both?`, buttons: [["", "Cancel"], ["both", "Keep both"], ["replace", "Replace", "main"]]}) : "new";
	if (!answer) return null;
	if (answer === "both") read.id = crypto.randomUUID();
	const record = {[kind]: read, title: known?.title ?? "", changed: Date.now(), exported: Date.now()};
	await store.pPut(record);
	return record;
}
/** A hidden input to pick files with. `pRead(file)` reads one, and `onDone` gets all that it gave. The user hears of those that it can't read. */
export function fileInput (pRead, onDone, {isMany = false} = {}) {
	const input = h("input", {type: "file", accept: ".json,application/json", multiple: isMany, hidden: true});
	input.onchange = async () => {
		const read = [];
		for (const file of input.files) {
			try {
				read.push(await pRead(file));
			} catch (e) {
				await pTell(isMany ? `“${file.name}” can't be opened` : "This file can't be opened", e.message);
			}
		}
		input.value = "";
		const found = read.filter(Boolean);
		if (found.length) onDone(found);
	};
	return input;
}
/** The button for the files of a store. `onDone(records)` gets what came in. */
export function importButton (store, {isMany, ...kind}, onDone) {
	const input = fileInput(file => pImport(store, file, kind), onDone, {isMany});
	return [h("button", {type: "button", class: "button", onclick: () => input.click()}, "Import"), input];
}

export const copyOf = (record, {kind, one}) => ({...record, [kind]: {...structuredClone(record[kind]), id: crypto.randomUUID(), name: `${record[kind].name || `Unnamed ${one}`} (copy)`}, changed: Date.now(), exported: null});
