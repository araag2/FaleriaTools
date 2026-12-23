import {h, icon, iconButton, toast} from "../../tools/shared/dom.js";
import {drawAbout} from "../creator/about.js";

/** Notes, and the story of the character. */

function drawNote (session, {id, title, text}) {
	const typed = key => evt => session.change(it => { it.notes.find(note => note.id === id)[key] = evt.target.value; }, {key: `note/${id}/${key}`});
	return h("article", {class: "own-notes"},
		h("div", {class: "note-head"},
			h("input", {"type": "text", "value": title, "placeholder": "Title", "ariaLabel": "Title", "data-key": `note/${id}/title`, "oninput": typed("title")}),
			iconButton("remove", "Delete this note", () => {
				session.change(it => { it.notes = it.notes.filter(note => note.id !== id); });
				toast("The note was deleted.", ["Undo", () => session.undo()]);
			}),
		),
		h("textarea", {"value": text, "placeholder": "People, places, plans...", "ariaLabel": "Note", "rows": 5, "data-key": `note/${id}/text`, "oninput": typed("text")}),
	);
}

export const notes = {
	title: "Notes",
	drawActions: session => h("button", {type: "button", class: "text-button", onclick: () => session.change(it => { it.notes.unshift({id: crypto.randomUUID(), title: "", text: ""}); })}, icon("add"), "Add a note"),
	draw: session => session.character.notes.length ? session.character.notes.map(it => drawNote(session, it)) : h("p", {class: "hint"}, "Nothing yet. Write down who you met, what you owe, and what to do next."),
};

export const about = {
	title: "About the character",
	draw: session => drawAbout(session),
};
