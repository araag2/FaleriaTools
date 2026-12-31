import {FormError} from "./fields.js";
import {h, logError} from "../shared/dom.js";
import {isDark} from "../shared/theme.js";

/** The right side: how the site shows an entry. The site's own code draws it, in a frame of its own (preview.html). */

const DELAY = 150;

export class Preview {
	constructor () {
		this._frame = h("iframe", {class: "preview-frame", title: "Preview", src: new URL("preview.html", import.meta.url).href});
		this._note = h("span", {class: "hint"});
		const distances = h("button", {type: "button", class: "text-button", title: "Show distances in feet, in meters, or both", hidden: true});
		this.el = h("aside", {class: "preview", ariaLabel: "Preview"}, h("div", {class: "preview-head"}, h("span", {class: "label"}, "On the site"), this._note, distances), this._frame);
		/** The frame's window with the site's code, once that has loaded. */
		this.pWindow = new Promise(resolve => {
			this._frame.onload = async () => {
				const win = this._frame.contentWindow;
				if (!win.pReady) await new Promise(r => win.addEventListener("siteloaded", r, {once: true}));
				await win.pReady;
				resolve(win);
			};
		});
		this.setTheme();
		// The site's code changes its texts by itself
		this.pWindow.then(({FaleriaUtil}) => {
			const draw = () => { distances.textContent = FaleriaUtil.getDistanceLabel(); };
			distances.onclick = () => { FaleriaUtil.pickNextDistanceUnit(); draw(); };
			distances.hidden = false;
			draw();
		});
	}

	/** Light or dark, like the editor. */
	async setTheme () {
		const win = await this.pWindow;
		win.document.documentElement.style.colorScheme = isDark() ? "dark" : "light";
		win.styleSwitcher.setTemporaryTheme(isDark() ? "night" : "day");
	}

	/** Show what `pGet` gives, a moment later: {prop, ent, properties, note}, or null to leave it as it is. Only the last call counts. */
	update (pGet, delay = DELAY) {
		clearTimeout(this._timer);
		const update = this._update = {};
		this._timer = setTimeout(async () => {
			const win = await this.pWindow;
			try {
				const shown = await pGet();
				if (!shown || this._update !== update) return;
				win.show(shown.prop, JSON.stringify(shown.ent), JSON.stringify(shown.properties));
				this._note.textContent = shown.note ?? "";
			} catch (e) { // half-typed values are normal here; the last good preview stays
				this._note.textContent = e instanceof FormError ? e.message : "Can't be shown yet";
				if (!(e instanceof FormError)) logError(e);
			}
		}, delay);
	}
}
