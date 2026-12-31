/** Runs inside preview.html, next to the site's own code. The editor waits for `pReady`, then calls `show`. */

const table = document.getElementById("entry");
const token = document.getElementById("token");
token.onerror = () => { token.hidden = true; };

/** The site's function that draws an entry: it finds some by the page they are on, and others by their type. */
function getRender (prop) {
	const page = Object.keys(UrlUtil.PAGE_TO_PROPS).find(it => UrlUtil.PAGE_TO_PROPS[it].includes(prop));
	const render = [UrlUtil.PROP_TO_PAGE[prop], prop, page].map(it => it && Renderer.hover.getFnRenderCompact(it, {isStatic: true})).find(Boolean);
	if (!render) throw new Error(`The site can't draw a "${prop}"`);
	return render;
}

const isFeatureRef = it => ["refClassFeature", "refSubclassFeature"].includes(it?.type);

/** A class or subclass as the site renders it: with its features as text, instead of references to them. */
function withFeatures ({_features = [], ...ent}, prop) {
	return {...ent, [`${prop}Features`]: _features.map(({name, level, entries = []}) => ({type: "entries", name: `Level ${level}: ${name}`, entries}))};
}

/** In the classic style, the site has the basics of a class only in the sidebar of its page. */
function drawClassBasics (cls) {
	const {getHtmlPtHitPoints, getHtmlPtSavingThrows, getHtmlPtSkills, getHtmlPtArmorProficiencies, getHtmlPtWeaponProficiencies, getHtmlPtToolProficiencies} = Renderer.class;
	const parts = [getHtmlPtHitPoints, getHtmlPtSavingThrows, getHtmlPtSkills, getHtmlPtArmorProficiencies, getHtmlPtWeaponProficiencies, getHtmlPtToolProficiencies]
		.map(fn => fn.call(Renderer.class, cls, {styleHint: "one"})).filter(Boolean);
	table.rows[0]?.insertAdjacentHTML("afterend", `<tr><td colspan="6" class="ve-pb-2">${parts.join("")}</td></tr>`);
}

/** The site reads the item properties of the custom books once, when it starts. These are the ones there are now. */
function updateProperties (properties) {
	for (const ent of properties) {
		const known = Renderer.item._propertyMap[ent.source?.toLowerCase()];
		if (known) delete known[ent.abbreviation?.toLowerCase()];
		Renderer.item._addProperty(ent);
	}
}

/**
 * Show an entry of the given type. `properties` are the item properties of the custom books.
 * Both come as JSON, because the site's code doesn't recognise lists made in another window.
 */
window.show = (prop, json, properties) => {
	updateProperties(JSON.parse(properties));
	const {scrollTop} = document.documentElement;
	const isClass = ["class", "subclass"].includes(prop);
	let ent = {...JSON.parse(json, (_, val) => Array.isArray(val) ? val.filter(it => !isFeatureRef(it)) : val), __prop: prop};
	if (isClass) ent = withFeatures(ent, prop);
	if (prop === "subrace") {
		[ent] = Renderer.race.mergeSubraces([ent]);
		prop = "race";
	}
	Renderer[prop]?.initParsed?.(ent);
	// Its kind, category and what its properties do
	if (["item", "baseitem", "itemGroup"].includes(prop)) Renderer.item.enhanceItem(ent);
	table.innerHTML = getRender(prop)(ent, {isCompact: false});
	if (prop === "class" && VetoolsConfig.get("styleSwitcher", "style") === "classic") drawClassBasics(ent);
	// The site draws the token next to the stat block, not in it
	const url = Renderer[prop]?.hasToken?.(ent) ? Renderer[prop].getTokenUrl(ent) : "";
	if (token.getAttribute("src") !== url) token.src = url;
	token.hidden = !url;
	// Links open the site; its hover windows need more room than this frame has
	for (const el of table.querySelectorAll("[onmouseover], [onclick]")) for (const name of el.getAttributeNames()) if (name.startsWith("on")) el.removeAttribute(name);
	document.documentElement.scrollTop = scrollTop;
};

const toHex = color => `#${color.match(/\d+/g).slice(0, 3).map(it => Number(it).toString(16).padStart(2, "0")).join("")}`;
const getColorOverrides = () => document.querySelector("[name='styles-faleria-source-colors']");

/** The site's own colors for the official books, by ID: those that faleria-config.json doesn't replace. */
window.getDefaultColors = () => {
	const [overrides, box] = [getColorOverrides(), document.body.appendChild(document.createElement("div"))];
	if (overrides) overrides.disabled = true;
	const samples = Object.keys(Parser.SOURCE_JSON_TO_FULL).map(id => {
		const el = box.appendChild(document.createElement("i"));
		el.className = Parser.sourceJsonToSourceClassname(id);
		return [id, el];
	});
	const plain = getComputedStyle(box).color;
	const out = Object.fromEntries(samples.map(([id, el]) => [id, getComputedStyle(el).color]).filter(([, color]) => color !== plain).map(([id, color]) => [id, toHex(color)]));
	box.remove();
	if (overrides) overrides.disabled = false;
	return out;
};

/** Show books in these colors from now on: {id: "#rrggbb"}. */
window.setColors = json => {
	getColorOverrides()?.remove();
	const {FaleriaUtil: util} = window;
	util._sourceColors = JSON.parse(json);
	util._doApplySourceColors();
};

// The names and colors of the custom books, and what items refer to
window.pReady = (async () => {
	await BrewUtil2.pInit();
	await BrewUtil2.pGetBrewProcessed();
	await Renderer.item.pPopulatePropertyAndTypeReference();
})();
window.dispatchEvent(new Event("siteloaded"));
