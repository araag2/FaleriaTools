import {h} from "../tools/shared/dom.js";

/**
 * Dragging something to a place, with the mouse, or with a finger after holding it for a moment. The browser's own way doesn't work on phones.
 * A place is an element with `data-drop`, its name. While something is dragged, those it can go to have the class `can-drop`, and the one below the pointer `is-over`.
 */

const START = 6; // pixels, before it isn't a click any more
const HOLD = 300; // milliseconds for a finger, which otherwise scrolls the page
const EDGE = 70; // pixels from the top and the bottom, where it scrolls

/** `getGhost()` gives what goes along with the pointer, `canDrop(name)` whether a place takes it, and `drop(name)` puts it there. */
export function makeDraggable (el, {getGhost, canDrop, drop}) {
	let ghost = null;
	let places = [];
	let at = null;
	let frame = 0;

	const placeBelow = () => document.elementFromPoint(at.x, at.y)?.closest(".can-drop") ?? null;
	const move = () => {
		ghost.style.translate = `${at.x}px ${at.y}px`;
		const over = placeBelow();
		for (const it of places) it.classList.toggle("is-over", it === over);
	};
	const scroll = () => {
		// A part of the page that scrolls by itself, or the page
		const pane = el.closest("[data-scroll]");
		const {top, bottom} = pane?.getBoundingClientRect() ?? {top: 0, bottom: innerHeight};
		const step = at.y < top + EDGE ? -10 : at.y > bottom - EDGE ? 10 : 0;
		if (step) { (pane ?? window).scrollBy(0, step); move(); }
		frame = requestAnimationFrame(scroll);
	};
	const begin = () => {
		ghost = h("div", {class: "ghost"}, getGhost());
		document.body.append(ghost);
		places = [...document.querySelectorAll("[data-drop]")].filter(it => canDrop(it.dataset.drop));
		for (const it of places) it.classList.add("can-drop");
		el.classList.add("is-dragged");
		document.documentElement.classList.add("is-dragging");
		move();
		frame = requestAnimationFrame(scroll);
	};
	const end = () => {
		cancelAnimationFrame(frame);
		ghost.remove();
		ghost = null;
		for (const it of places) it.classList.remove("can-drop", "is-over");
		el.classList.remove("is-dragged");
		document.documentElement.classList.remove("is-dragging");
	};

	el.addEventListener("pointerdown", down => {
		if (down.button || !down.isPrimary || down.target.closest("input, textarea, select")) return;
		const isTouch = down.pointerType === "touch";
		const listening = new AbortController();
		const on = (type, fn) => window.addEventListener(type, fn, {signal: listening.signal});
		at = {x: down.clientX, y: down.clientY};
		const holding = isTouch ? setTimeout(() => { begin(); navigator.vibrate?.(10); }, HOLD) : null;
		const stop = () => {
			clearTimeout(holding);
			listening.abort();
			if (ghost) end();
		};
		on("pointermove", evt => {
			if (evt.pointerId !== down.pointerId) return;
			const isFar = Math.hypot(evt.clientX - down.clientX, evt.clientY - down.clientY) > START;
			if (!ghost && isFar && isTouch) return stop(); // scrolling
			at = {x: evt.clientX, y: evt.clientY};
			if (!ghost && isFar) begin();
			if (ghost) move();
		});
		on("pointerup", evt => {
			if (evt.pointerId !== down.pointerId) return;
			if (!ghost) return stop();
			const name = placeBelow()?.dataset.drop;
			// It wasn't a click
			const noClick = click => { click.stopPropagation(); click.preventDefault(); };
			window.addEventListener("click", noClick, {capture: true, once: true});
			setTimeout(() => window.removeEventListener("click", noClick, {capture: true}));
			stop();
			if (name) drop(name);
		});
		on("pointercancel", stop);
		on("keydown", evt => { if (evt.key === "Escape") stop(); });
	});
	// While it is dragged, a finger doesn't scroll the page, and holding it opens no menu
	el.addEventListener("touchmove", evt => { if (ghost) evt.preventDefault(); }, {passive: false});
	el.addEventListener("contextmenu", evt => { if (ghost) evt.preventDefault(); });
	el.addEventListener("dragstart", evt => evt.preventDefault());
	return el;
}
