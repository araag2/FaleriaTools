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

/** What to do with those of a file that are already there: "replace", "both", "skip", or null for nothing at all. */
function pAskAboutKnown (known, count, {kind, one}) {
	const nameOf = it => it[kind].name || `Unnamed ${one}`;
	if (count === 1) return pAsk({title: `You already have this ${one}`, text: `Replace "${nameOf(known[0])}" with the one from the file, or keep both?`, buttons: [["", "Cancel"], ["both", "Keep both"], ["replace", "Replace", "main"]]});
	return pAsk({
		title: `You already have ${known.length < count ? `${known.length} of ` : ""}these ${count} ${one}s`,
		text: `${known.map(nameOf).join(", ")}. What was changed here since that copy was made is lost if you replace them.`,
		class: "is-list",
		buttons: [["skip", known.length < count ? "Only add the others" : "Leave mine as they are", "main"], ["both", "Keep both"], ["replace", "Replace mine with those from the file"], ["", "Cancel"]],
	});
}
/** Put what is in a file of the user in the store. Gives the records that came in. */
async function pImport (store, file, {kind, one}) {
	const files = await store.pReadFiles(file);
	const before = await Promise.all(files.map(it => store.pGet(it.id)));
	const known = before.filter(Boolean);
	const answer = known.length ? await pAskAboutKnown(known, files.length, {kind, one}) : "new";
	if (!answer) return [];
	const records = [];
	for (const [i, it] of files.entries()) {
		if (before[i] && answer === "skip") continue;
		if (before[i] && answer === "both") it.id = crypto.randomUUID();
		records.push({[kind]: it, title: before[i]?.title ?? "", changed: Date.now(), exported: Date.now()});
	}
	await store.pAdd(records);
	return records;
}
/** A hidden input to pick files with. `pRead(file)` gives a list of what is in one, and `onDone` gets all of it. The user hears of those that it can't read. */
export function fileInput (pRead, onDone, {isMany = false} = {}) {
	const input = h("input", {type: "file", accept: ".json,application/json", multiple: isMany, hidden: true});
	input.onchange = async () => {
		const read = [];
		for (const file of input.files) {
			try {
				read.push(...await pRead(file));
			} catch (e) {
				await pTell(isMany ? `“${file.name}” can't be opened` : "This file can't be opened", e.message);
			}
		}
		input.value = "";
		if (read.length) onDone(read);
	};
	return input;
}
/** The button for the files of a store. `onDone(records)` gets what came in. */
export function importButton (store, {isMany, ...kind}, onDone) {
	const input = fileInput(file => pImport(store, file, kind), onDone, {isMany});
	return [h("button", {type: "button", class: "button", onclick: () => input.click()}, "Import"), input];
}

export const copyOf = (record, {kind, one}) => ({...record, [kind]: {...structuredClone(record[kind]), id: crypto.randomUUID(), name: `${record[kind].name || `Unnamed ${one}`} (copy)`}, created: Date.now(), changed: Date.now(), exported: null});
