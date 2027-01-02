// A letter that prints its first page on letterhead from one tray and the rest on plain paper from another

import * as fs from "fs";
import { Document, HeadingLevel, Packer, Paragraph } from "docx";

// The tray codes Windows defines. A printer can have others, which its driver lists
const UPPER_TRAY = 1;
const LOWER_TRAY = 2;

const doc = new Document({
    sections: [
        {
            properties: { page: { paperSource: { first: UPPER_TRAY, other: LOWER_TRAY } } },
            children: [
                new Paragraph("Dear Ms. Alvarez,"),
                new Paragraph("Thank you for choosing us to renovate your kitchen. Our quote is on the next page."),
                new Paragraph("This page prints from the upper tray, which holds the letterhead."),
                new Paragraph({ text: "Quote", heading: HeadingLevel.HEADING_1, pageBreakBefore: true }),
                new Paragraph("Cabinets, worktops and fitting: $12,400"),
                new Paragraph("This page prints from the lower tray, which holds plain paper."),
            ],
        },
        {
            // Without a paperSource, the section prints from the printer's default tray
            children: [
                new Paragraph({ text: "Terms and Conditions", heading: HeadingLevel.HEADING_1 }),
                new Paragraph("The quote is valid for 30 days."),
                new Paragraph("This section has no paper source, so this page prints from the printer's default tray."),
            ],
        },
    ],
});

Packer.toBuffer(doc).then((buffer) => {
    fs.writeFileSync("My Document.docx", buffer);
});
