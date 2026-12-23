import {h, icon, menuButton, pAsk, pTell, toast} from "../tools/shared/dom.js";
import {deviceNote} from "./install.js";
import {showGuide} from "./guide.js";
import {newCharacter} from "./model/character.js";
import {portrait} from "./view.js";
import {themeButton} from "../tools/shared/theme.js";

/** The first screen: the characters on this device. */

const DAY = 24 * 60 * 60 * 1000;
function ago (time) {
	const days = Math.floor((new Date().setHours(0, 0, 0, 0) - new Date(time).setHours(0, 0, 0, 0)) / DAY);
	return days <= 0 ? "today" : days === 1 ? "yesterday" : days < 30 ? `${days} days ago` : new Date(time).toLocaleDateString();
}

export async function pShowList (root, {store, open}) {
	const records = await store.pList();
	const again = () => pShowList(root, {store, open});

	const card = record => {
		const {character: {id, name, details}, title, changed, exported} = record;
		const shown = name || "Unnamed character";
		return h("article", {class: "character"},
			h("button", {type: "button", class: "character-main", onclick: () => open(id)},
				portrait(details.picture, name),
				h("span", {}, h("strong", {}, shown), h("span", {}, title), h("small", {class: "hint"}, `Changed ${ago(changed)} · ${exported ? `Exported ${ago(exported)}` : "Never exported"}`)),
			),
			menuButton(icon("more"), () => [
				["Edit choices", () => open(id, "create")],
				["Export as a file", async () => { await store.pExport(id); again(); }],
				["Duplicate", async () => {
					await store.pPut({...record, character: {...structuredClone(record.character), id: crypto.randomUUID(), name: `${shown} (copy)`}, changed: Date.now(), exported: null});
					again();
				}],
				null,
				["Delete", async () => {
					await store.pDelete(id);
					await again();
					toast(`${shown} was deleted.`, ["Undo", async () => { await store.pPut(record); again(); }]);
				}, {isDanger: true}],
			], {class: "icon-button", title: "More", ariaLabel: `More for ${shown}`}),
		);
	};

	const file = h("input", {type: "file", accept: ".json,application/json", hidden: true});
	file.onchange = async () => {
		try {
			const character = await store.pReadFile(file.files[0]);
			const known = await store.pGet(character.id);
			const answer = known ? await pAsk({title: "You already have this character", text: `Replace "${known.character.name || "Unnamed character"}" with the one from the file, or keep both?`, buttons: [["", "Cancel"], ["both", "Keep both"], ["replace", "Replace", "main"]]}) : "new";
			if (!answer) return;
			if (answer === "both") character.id = crypto.randomUUID();
			await store.pPut({character, title: known?.title ?? "", changed: Date.now(), exported: Date.now()});
			open(character.id);
		} catch (e) {
			await pTell("This file can't be opened", e.message);
		} finally {
			file.value = "";
		}
	};

	const create = () => open(newCharacter().id, "create");
	root.replaceChildren(h("main", {class: "home"},
		h("header", {class: "home-head"},
			h("div", {}, h("h1", {}, "Your characters"), h("p", {class: "hint"}, "They are saved on this device. Export one to keep a copy, or to move it to another device. ", h("button", {type: "button", class: "text-button", onclick: showGuide}, "How it works"))),
			h("div", {class: "buttons"},
				themeButton(),
				h("button", {type: "button", class: "button", onclick: () => file.click()}, "Import"),
				!!records.length && h("button", {type: "button", class: "button main", onclick: create}, icon("add"), "New character"),
			),
			file,
		),
		records.length
			? h("div", {class: "characters"}, records.map(card))
			: h("div", {class: "home-empty"}, h("p", {}, "No characters yet."), h("button", {type: "button", class: "button main", onclick: create}, icon("add"), "Create your first character")),
		deviceNote(),
	));
}
