import {h, icon, logError, toast} from "../tools/shared/dom.js";

/** The app on the device: it keeps its files there for use without internet (offline.js does the work), says when there is a new version, and can be installed. */

const HOUR = 60 * 60 * 1000;

performance.setResourceTimingBufferSize(1000); // the browser's list of what was loaded, from which the app knows its files

let isReady = false;
let install = null; // the browser's question, once it offers to install the app
const note = h("div", {class: "home-device"});

function draw () {
	note.replaceChildren(...[
		isReady && h("span", {class: "hint"}, icon("check"), "Also works without internet"),
		!!install && h("button", {type: "button",
			class: "text-button",
			onclick: async () => {
				const question = install;
				install = null; // it can only be asked once
				await question.prompt();
				draw();
			}}, icon("add"), "Install as an app"),
		// Safari on phones and tablets has no such question, only a menu
		navigator.standalone === false && h("span", {class: "hint"}, "To install it, tap Share, then \"Add to Home Screen\""),
	].filter(Boolean));
}
addEventListener("beforeinstallprompt", evt => {
	evt.preventDefault();
	install = evt;
	draw();
});
addEventListener("appinstalled", () => { install = null; draw(); });

/** What the first screen says about it. It changes by itself. */
export function deviceNote () {
	draw();
	return note;
}

async function pKeep (books) {
	const {serviceWorker} = navigator;
	serviceWorker.addEventListener("message", ({data}) => {
		if (data.isReady) { isReady = true; draw(); }
		if (data.isUpdated) toast("There is a new version of the app and the books.", ["Use it now", () => location.reload()]);
	});
	await serviceWorker.register("characters/offline.js", {updateViaCache: "none"});
	const {active} = await serviceWorker.ready;
	const later = await books.pListLaterFiles();
	const loaded = performance.getEntriesByType("resource").map(it => it.name.split("#")[0]);
	const keep = [...loaded, ...later].map(it => new URL(it, document.baseURI).href).filter(it => it.startsWith(document.baseURI));
	active.postMessage({keep: [...new Set(keep)]});

	// An installed app can stay open for days
	let checked = Date.now();
	document.addEventListener("visibilitychange", () => {
		if (document.hidden || Date.now() - checked < HOUR) return;
		checked = Date.now();
		serviceWorker.controller?.postMessage({isCheck: true});
	});
}
/** Once everything is loaded. Only on the live site: elsewhere, such as in the Faleria Editor, the books change all the time. */
export function keepOnDevice (books) {
	if (location.protocol === "https:" && navigator.serviceWorker) pKeep(books).catch(logError);
}
