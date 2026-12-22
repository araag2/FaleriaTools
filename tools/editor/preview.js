/** Runs inside preview.html, next to the site's own code. The editor waits for `pReady`, then calls `show`. */

const table = document.getElementById("entry");
const token = document.getElementById("token");
token.onerror = () => { token.hidden = true; };

/** Show an entry of the given type. It comes as JSON, because the site's code doesn't recognise lists made in another window. */
window.show = (prop, json) => {
	const render = Renderer.hover.getFnRenderCompact(UrlUtil.PROP_TO_PAGE[prop] ?? prop, {isStatic: true});
	const {scrollTop} = document.documentElement;
	const ent = {...JSON.parse(json), __prop: prop};
	Renderer[prop]?.initParsed?.(ent);
	table.innerHTML = render ? render(ent, {isCompact: false}) : "";
	// The site draws the token next to the stat block, not in it
	const url = Renderer[prop]?.hasToken?.(ent) ? Renderer[prop].getTokenUrl(ent) : "";
	if (token.getAttribute("src") !== url) token.src = url;
	token.hidden = !url;
	// Links open the site; its hover windows need more room than this frame has
	for (const el of table.querySelectorAll("[onmouseover], [onclick]")) for (const name of el.getAttributeNames()) if (name.startsWith("on")) el.removeAttribute(name);
	document.documentElement.scrollTop = scrollTop;
};

// The names and colors of the custom books, and what items refer to
window.pReady = (async () => {
	await BrewUtil2.pInit();
	await BrewUtil2.pGetBrewProcessed();
	await Renderer.item.pPopulatePropertyAndTypeReference();
})();
window.dispatchEvent(new Event("siteloaded"));
