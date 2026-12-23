import {h, icon, labelled, toast} from "../../tools/shared/dom.js";
import {portrait} from "../view.js";

/** The picture and the story. */

const SHORT = [["pronouns", "Pronouns"], ["age", "Age"], ["height", "Height"], ["alignment", "Alignment"]];
const ALIGNMENTS = ["Lawful good", "Neutral good", "Chaotic good", "Lawful neutral", "Neutral", "Chaotic neutral", "Lawful evil", "Neutral evil", "Chaotic evil"];
const LONG = [["appearance", "Appearance"], ["traits", "Personality traits"], ["ideals", "Ideals"], ["bonds", "Bonds"], ["flaws", "Flaws"], ["story", "Backstory"]];
const PICTURE_SIZE = 512;

/** A picture as text to keep in the character: square, and small enough for a file. */
async function pReadPicture (file) {
	const image = await createImageBitmap(file);
	const side = Math.min(image.width, image.height);
	const size = Math.min(side, PICTURE_SIZE);
	const canvas = h("canvas", {width: size, height: size});
	// A tall picture is usually a person: keep the top
	canvas.getContext("2d").drawImage(image, (image.width - side) / 2, (image.height - side) / 5, side, side, 0, 0, size, size);
	return canvas.toDataURL("image/webp", 0.85);
}

const typed = (session, key, tag, props = {}) => h(tag, {...props, "value": session.character.details[key] ?? "", "data-key": `details/${key}`, "oninput": evt => session.change(it => { it.details[key] = evt.target.value; }, {key: `details/${key}`})});

/** Fields for longer texts, all of them or those with the `keys`. */
export const drawTexts = (session, keys = null, rows = 3) => LONG.filter(([key]) => !keys || keys.includes(key)).map(([key, label]) => labelled(label, typed(session, key, "textarea", {rows})));

/** The picture, and what the character looks like in a few words. */
export function drawLooks (session) {
	const {character} = session;
	const {details} = character;
	const file = h("input", {type: "file", accept: "image/*", hidden: true});
	file.onchange = async () => {
		try {
			const picture = await pReadPicture(file.files[0]);
			session.change(it => { it.details.picture = picture; });
		} catch {
			toast("This picture can't be read.");
		}
	};
	return [
		h("div", {class: "picture-row"},
			portrait(details.picture, character.name),
			h("div", {class: "buttons"},
				h("button", {type: "button", class: "button", onclick: () => file.click()}, icon("picture"), details.picture ? "Another picture" : "Add a picture"),
				details.picture && h("button", {type: "button", class: "text-button", onclick: () => session.change(it => { delete it.details.picture; })}, "Remove"),
			),
			file,
		),
		h("div", {class: "fields"}, SHORT.map(([key, label]) => labelled(label, typed(session, key, "input", {type: "text", ...(key === "alignment" ? {list: "alignments"} : {})})))),
		h("datalist", {id: "alignments"}, ALIGNMENTS.map(it => h("option", {value: it}))),
	];
}

export const drawAbout = session => h("div", {class: "about-step"}, drawLooks(session), h("div", {class: "fields is-long"}, drawTexts(session)));
