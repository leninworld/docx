// Example of mirrored indents, which swap sides on even pages, for a document printed on both sides

import * as fs from "fs";
import { Document, HeadingLevel, MultiplePagesType, Packer, Paragraph } from "docx";

const quote = "It is a truth universally acknowledged, that a single man in possession of a good fortune, must be in want of a wife.";
// The indent on the inside, beside the binding, and a wider one on the outside
const indent = { left: 360, right: 3600 };

// Both pages have the same paragraphs. In Word, the mirrored quote is indented more on the right of page 1 and on the left
// of page 2, and the other one on the right of both
const page = (heading: string): readonly Paragraph[] => [
    new Paragraph({ text: heading, heading: HeadingLevel.HEADING_1 }),
    new Paragraph("With mirrored indents, the wider indent is always on the outside, away from the binding:"),
    new Paragraph({ text: quote, indent, mirrorIndents: true, spacing: { before: 240, after: 240 } }),
    new Paragraph("Without them, it is always on the right, which is beside the binding on an even page:"),
    new Paragraph({ text: quote, indent, spacing: { before: 240 } }),
];

const doc = new Document({
    multiplePages: { type: MultiplePagesType.MIRROR_MARGINS },
    // Each section starts on a new page
    sections: [{ children: page("Page 1, a right-hand page") }, { children: page("Page 2, a left-hand page") }],
});

Packer.toBuffer(doc).then((buffer) => {
    fs.writeFileSync("My Document.docx", buffer);
});
