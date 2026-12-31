import assert from "node:assert/strict";
import {test} from "node:test";
import {INDENT, entriesToText, textToEntries} from "../shared/text.js";

/** The text of the editor and the character app, and the entries that are stored. */

const isKept = txt => assert.equal(entriesToText(textToEntries(txt)), txt);

test("a paragraph is indented if the writer starts it with a tab or spaces, and lines up otherwise", () => {
	assert.deepEqual(textToEntries("One.\n\nTwo."), ["One.", "Two."]);
	for (const space of ["\t", "  ", "    ", INDENT]) assert.deepEqual(textToEntries(`One.\n\n${space}Two.\nIt goes on.`), ["One.", `${INDENT}Two. It goes on.`], JSON.stringify(space));
	assert.deepEqual(textToEntries("One.\n\n Two."), ["One.", "Two."], "a single space is a slip");
	assert.deepEqual(textToEntries(`${INDENT}One.\n\n\n\n  Two.\n\n`), [`${INDENT}One.`, `${INDENT}Two.`]);
	assert.deepEqual(textToEntries("  \n\t\n"), []);
	isKept(`One.\n\n${INDENT}Two.\n\nThree.`);
	isKept(`${INDENT}One.`);
});

test("a line with dashes ends the text of a heading", () => {
	const section = {type: "entries", name: "Cut", entries: ["One.", "Two."]};
	assert.deepEqual(textToEntries("Before.\n\n## Cut\nOne.\n\nTwo.\n\n---\n\nAfter.\n\nMore."), ["Before.", section, "After.", "More."]);
	for (const line of ["\n---\n", "\r\n---\r\n", "\n\n  ----- \n\n"]) assert.deepEqual(textToEntries(`## Cut\nOne.\n\nTwo.${line}After.`), [section, "After."], JSON.stringify(line));
	assert.deepEqual(textToEntries("---\n\nOne.\n\n---"), ["One."], "without a heading, there is nothing to end");
	assert.deepEqual(textToEntries("## Cut\nOne.\n\nTwo.\n---\n## Cut\nOne.\n\nTwo."), [section, section]);
	assert.equal(entriesToText([section, "After.", section]), "## Cut\n\nOne.\n\nTwo.\n\n---\n\nAfter.\n\n## Cut\n\nOne.\n\nTwo.");
	assert.equal(entriesToText(["---"]), null, "a text that looks like one is kept as it is");
	isKept(entriesToText([section, "After.", {type: "list", items: ["a", "b"]}, section]));
});

test("only paragraphs are indented", () => {
	assert.deepEqual(textToEntries("  - One\n  - Two"), [{type: "list", items: ["One", "Two"]}]);
	assert.deepEqual(textToEntries("  ## Name\nOne.\n\n  Two."), [{type: "entries", name: "Name", entries: ["One.", `${INDENT}Two.`]}]);
	assert.deepEqual(textToEntries("## Name\n  One."), [{type: "entries", name: "Name", entries: [`${INDENT}One.`]}]);
	assert.equal(entriesToText([`${INDENT} One.`]), null, "anything else in front of a text is kept as it is");
	assert.equal(entriesToText([INDENT]), null);
});

test("tables", () => {
	const table = {type: "table", caption: "Exhaustion", colLabels: ["Level", "Effect"], colStyles: ["col-2 text-center", "col-10"], rows: [["1", "Disadvantage on {@skill Stealth|PHB|stealthy} checks"], ["2", "Speed halved"]]};
	const txt = "Table: Exhaustion\n| Level | Effect |\n| 1 | Disadvantage on {@skill Stealth|PHB|stealthy} checks |\n| 2 | Speed halved |";
	assert.equal(entriesToText([table]), txt);
	assert.deepEqual(textToEntries(txt), [table], "a | inside a link doesn't end the cell, and a short first column is the usual");
	const wide = {...table, colStyles: ["col-4", "col-8 text-right"]};
	assert.match(entriesToText([wide]), /^\|-4-\|-8-:\|$/m);
	assert.deepEqual(textToEntries(entriesToText([wide])), [wide]);
	assert.deepEqual(textToEntries("Before.\n| A | B |\n| 1 | 2 |\nAfter.").map(it => it.type ?? it), ["Before.", "table", "After."], "it needs no blank lines around it");
	isKept("One.\n\n| A | B |\n| 1 | 2 |\n\nTwo.");
	const [{rows}] = textToEntries("| A | B |\n| 1 |  |");
	assert.deepEqual(rows, [["1", ""]]);
	assert.equal(entriesToText([{type: "table", colLabels: ["A"], rows: [[{type: "cell", roll: {exact: 1}}]]}]), null, "one with more than text is kept as it is");
});
