import {h, icon, menuButton} from "../../tools/shared/dom.js";
import {redraw} from "../view.js";
import {themeButton} from "../../tools/shared/theme.js";
import {openCount, stepsFor} from "./steps.js";
import {drawSummary} from "./summary.js";

/** The creator: the steps, the one that is open, and what the character is like so far. Gives the function that draws it again after a change. */
export function showCreator (root, session, {step: stepId, go, id}) {
	const steps = () => stepsFor(session);
	const current = () => steps().find(it => it.id === stepId) ?? steps()[0];
	const open = step => go(id, "create", step);

	const name = h("input", {
		type: "text",
		class: "name-input",
		placeholder: "Name your character",
		ariaLabel: "Name",
		value: session.character.name,
		maxLength: 80,
		oninput: () => session.change(it => { it.name = name.value; }, {key: "name"}),
	});
	const nav = h("nav", {class: "steps", ariaLabel: "Steps"});
	const stepMenu = h("div", {class: "step-menu"});
	const content = h("div", {class: "step-content"});
	const summary = h("aside", {class: "summary"});
	const foot = h("footer", {class: "step-foot"});

	/** "2 Race", and at the end how much is left to choose, or a check mark. */
	const describe = (step, i) => {
		const count = openCount(step, session);
		return [h("span", {class: "step-number"}, i + 1), h("span", {class: "step-label"}, step.label), count ? h("small", {class: "step-left"}, `${count} left`) : h("span", {class: "step-done", title: "Done"}, icon("check"))];
	};
	const drawFrame = () => {
		const all = steps();
		const step = current();
		const at = all.indexOf(step);
		redraw(nav, all.map((it, i) => h("button", {"type": "button", "class": "step", "ariaCurrent": it === step ? "step" : null, "data-key": it.id, "onclick": () => open(it.id)}, describe(it, i))));
		redraw(stepMenu, menuButton([`${at + 1} of ${all.length}: ${step.label}`, icon("down")], () => all.map((it, i) => [describe(it, i), () => open(it.id), {isCurrent: it === step}]), {class: "button"}));
		const [before, after] = [all[at - 1], all[at + 1]];
		redraw(foot,
			before ? h("button", {type: "button", class: "button", onclick: () => open(before.id)}, icon("back"), before.label) : h("span"),
			after
				? h("button", {type: "button", class: "button main", onclick: () => open(after.id)}, after.label, icon("open"))
				: h("button", {type: "button", class: "button main", onclick: () => go(id)}, "Open the character sheet", icon("open")),
		);
		redraw(summary, drawSummary(session, {open, steps: all}));
	};
	const drawStep = () => {
		const step = current();
		redraw(content, h("h1", {}, step.title ?? step.label), step.hint && h("p", {class: "hint step-hint"}, step.hint), step.draw(session));
	};

	root.replaceChildren(h("div", {class: "creator"},
		h("header", {class: "bar"},
			h("button", {type: "button", class: "icon-button", title: "Your characters", ariaLabel: "Your characters", onclick: () => go()}, icon("back")),
			name,
			stepMenu,
			themeButton(),
			h("button", {type: "button", class: "button to-sheet", onclick: () => go(id)}, "Character sheet"),
		),
		h("div", {class: "creator-panes"}, nav, h("main", {class: "step-main"}, content, foot), summary),
	));
	drawFrame();
	drawStep();
	scrollTo(0, 0);
	return ({isTyping}) => {
		drawFrame();
		if (!isTyping) {
			if (name.value !== session.character.name) name.value = session.character.name;
			drawStep();
		}
	};
}
