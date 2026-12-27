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

test("only paragraphs are indented", () => {
	assert.deepEqual(textToEntries("  - One\n  - Two"), [{type: "list", items: ["One", "Two"]}]);
	assert.deepEqual(textToEntries("  ## Name\nOne.\n\n  Two."), [{type: "entries", name: "Name", entries: ["One.", `${INDENT}Two.`]}]);
	assert.deepEqual(textToEntries("## Name\n  One."), [{type: "entries", name: "Name", entries: [`${INDENT}One.`]}]);
	assert.equal(entriesToText([`${INDENT} One.`]), null, "anything else in front of a text is kept as it is");
	assert.equal(entriesToText([INDENT]), null);
});
