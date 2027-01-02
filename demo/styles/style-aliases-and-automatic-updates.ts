// Styles with alternate names, and a style that updates when a paragraph in it is formatted by hand

import * as fs from "fs";
import { BorderStyle, Document, HeadingLevel, Packer, Paragraph } from "docx";

const doc = new Document({
    styles: {
        default: {
            // Word shows this style as "Heading 1,h1,Chapter", and applies it by any of the three names
            heading1: { aliases: ["h1", "Chapter"], autoRedefine: true },
            // The same kind of style without the two options
            heading2: {},
        },
        paragraphStyles: [
            {
                id: "SafetyNotice",
                name: "Safety Notice",
                aliases: ["sn", "Warning"],
                basedOn: "Normal",
                quickFormat: true,
                run: { color: "C00000", bold: true },
                paragraph: { border: { left: { style: BorderStyle.SINGLE, size: 24, space: 8, color: "C00000" } } },
            },
        ],
    },
    sections: [
        {
            children: [
                new Paragraph({ text: "A style that updates automatically", heading: HeadingLevel.HEADING_1 }),
                new Paragraph(
                    "In Word, select the whole heading above and change its color. Heading 1 has autoRedefine, so the style takes the new color, and the last heading on this page changes too.",
                ),
                new Paragraph({ text: "A style that doesn't", heading: HeadingLevel.HEADING_2 }),
                new Paragraph(
                    "Now change the color of the heading above. Heading 2 doesn't have autoRedefine, so only that heading changes, and the next one stays as it was.",
                ),
                new Paragraph({ text: "Styles with alternate names", heading: HeadingLevel.HEADING_2 }),
                new Paragraph({ text: "This paragraph is in the Safety Notice style.", style: "SafetyNotice" }),
                new Paragraph(
                    "Click in this paragraph and press Ctrl+Shift+S in Word for Windows to open Apply Styles. Type sn or Warning, which are aliases of Safety Notice, and press Enter. This paragraph then looks like the one above.",
                ),
                new Paragraph(
                    "Type h1 or Chapter instead to make it a Heading 1. The Styles pane lists the aliases after each style's name.",
                ),
                new Paragraph({ text: "Another heading in Heading 1", heading: HeadingLevel.HEADING_1 }),
            ],
        },
    ],
});

Packer.toBuffer(doc).then((buffer) => {
    fs.writeFileSync("My Document.docx", buffer);
});
