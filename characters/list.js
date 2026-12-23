import {copyOf, drawHome, drawNone, importButton, savedNote} from "./files.js";
import {h, icon, menuButton, toast} from "../tools/shared/dom.js";
import {newCharacter} from "./model/character.js";
import {portrait} from "./view.js";
import {showGuide} from "./guide.js";

/** The first screen: the characters on this device. The encounters have one of their own, encounter/home.js. */

const KIND = {kind: "character", one: "character"};

export async function pShowList (root, {stores: {character: store}, go}) {
	const records = await store.pList();
	const again = () => pShowList(root, {stores: {character: store}, go});

	const card = record => {
		const {character, title} = record;
		const {id} = character;
		const shown = character.name || "Unnamed character";
		return h("article", {class: "character"},
			h("button", {type: "button", class: "character-main", onclick: () => go(id)},
				portrait(character.details.picture, character.name),
				h("span", {}, h("strong", {}, shown), h("span", {}, title), h("small", {class: "hint"}, savedNote(record))),
			),
			menuButton(icon("more"), () => [
				["Edit choices", () => go(id, "create")],
				["Export as a file", async () => { await store.pExport(id); again(); }],
				["Duplicate", async () => { await store.pPut(copyOf(record, KIND)); again(); }],
				null,
				["Delete", async () => {
					await store.pDelete(id);
					await again();
					toast(`${shown} was deleted.`, ["Undo", async () => { await store.pPut(record); again(); }]);
				}, {isDanger: true}],
			], {class: "icon-button", title: "More", ariaLabel: `More for ${shown}`}),
		);
	};

	const create = label => h("button", {type: "button", class: "button main", onclick: () => go(newCharacter().id, "create")}, icon("add"), label);
	root.replaceChildren(drawHome({
		kind: "character",
		title: "Your characters",
		about: ["They are saved on this device. Export one to keep a copy, or to move it to another device. ", h("button", {type: "button", class: "text-button", onclick: showGuide}, "How it works")],
		buttons: [importButton(store, KIND, ([record]) => go(record.character.id)), !!records.length && create("New character")],
		content: records.length ? h("div", {class: "characters"}, records.map(card)) : drawNone("No characters yet.", create("Create your first character")),
		go,
	}));
}
