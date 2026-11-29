import { loadCultureFiles } from '../common/culture-loader';
import { Button } from '@syncfusion/ej2-buttons';
import {
  Presentation,
  SlideLayoutType,
  HorizontalAlignmentType,
  TextSpacingType
} from '@syncfusion/ej2-pptx';

/** The adventure image shipped with the sample, next to this TS file. */
const IMAGE_URL1: string = 'https://document.syncfusion.com/content/powerpoint-resources/cycleLogo.jpg';

/** Fetch the sample image as raw bytes for embedding into the presentation. */
async function fetchBytes(url: string): Promise<Uint8Array> {
    const response: Response = await fetch(url, { cache: 'no-cache' });
    if (!response.ok) {
        throw new Error(`Failed to load ${url}: ${response.status} ${response.statusText}`);
    }
    return new Uint8Array(await response.arrayBuffer());
}

async function createAndDownloadSlidePresentation() {
    const PT: number = 72;      // 1 inch = 72 points
    const SLIDE_W: number = 960; // 13.33" widescreen (sldSz 12192000 EMU / 12700)
    const SLIDE_H: number = 540; // 7.5"  (sldSz  6858000 EMU / 12700)

    // Create a presentation instance.
    const presentation = Presentation.create();

    // =====================================================================
    // SLIDE 1: Title Only layout — centered title
    // =====================================================================
    const slide1 = presentation.slides.add({ layout: SlideLayoutType.Blank });

    const titleW: number = 10.32 * PT;
    const titleH: number = 2 * PT;

    const titleBox = slide1.shapes.addTextBox({
        bounds: {
            // horizontally centered: (960 - 743.04) / 2
            x: (SLIDE_W - titleW) / 2,
            // vertically centered: (540 - 144) / 2 — centers the block on the page
            y: (SLIDE_H - titleH) / 2,
            width: titleW,
            height: titleH
        },
        name: 'Title 1'
    });

    const titlePara = titleBox.textBody.addParagraph();
    if (titlePara) {
        titlePara.horizontalAlignment = HorizontalAlignmentType.Center;
        const titleRun = titlePara.addTextPart('ESSENTIAL PRESENTATION');
        titleRun.font.fontName = 'HelveticaNeue LT 65 Medium';
        titleRun.font.fontSize = 48;
        titleRun.font.bold = true;
    }

    // =====================================================================
    // SLIDE 2: Section Header layout — heading + lorem paragraphs
    // =====================================================================
    const slide2 = presentation.slides.add({ layout: SlideLayoutType.Blank });

    const headingBox = slide2.shapes.addTextBox({
        bounds: {
            x: 0.77 * PT,
            y: 0.32 * PT,
            width: 7.96 * PT,
            height: 0.99 * PT
        },
        name: 'Heading'
    });
    const headingRun = headingBox.textBody.addParagraph().addTextPart('Slide with simple text');
    if (headingRun) {
        headingRun.font.fontName = 'Helvetica CE 35 Thin';
        headingRun.font.fontSize = 40;
    }

    const LOREM: string[] = [
        'Lorem ipsum dolor sit amet, lacus amet amet ultricies. Quisque mi venenatis morbi libero, orci dis, mi ut et class porta, massa ligula magna enim, aliquam orci vestibulum tempus.',
        'Turpis facilisis vitae consequat, cum a a, turpis dui consequat massa in dolor per, felis non amet.',
        'Auctor eleifend in omnis elit vestibulum, donec non elementum tellus est mauris, id aliquam, at lacus, arcu pretium proin lacus dolor et. Eu tortor, vel ultrices amet dignissim mauris vehicula.',
        'Vestibulum duis integer diam mi libero felis, sollicitudin id dictum etiam blandit lacus, ac condimentum magna dictumst interdum et,',
        'nam commodo mi habitasse enim fringilla nunc, amet aliquam sapien per tortor luctus. Conubia voluptates at nunc, congue lectus, malesuada nulla.',
        '',
        'Rutrum quo morbi, feugiat sed mi turpis, ac cursus integer ornare dolor. Purus dui in et tincidunt, sed eros pede adipiscing tellus, est suscipit nulla,',
        'Auctor eleifend in omnis elit vestibulum, donec non elementum tellus est mauris, id aliquam, at lacus, arcu pretium proin lacus dolor et. Eu tortor, vel ultrices amet dignissim mauris vehicula.',
        'arcu nec fringilla vel aliquam, mollis lorem rerum hac vestibulum ante nullam. Volutpat a lectus, lorem pulvinar quis. Lobortis vehicula in imperdiet orci urna.'
    ];

    const bodyBox = slide2.shapes.addTextBox({
        bounds: {
            x: 1.21 * PT,
            y: 1.66 * PT,
            width: 10.08 * PT,
            height: 5.13 * PT
        },
        name: 'Content'
    });
    if (bodyBox.textBody) {
        for (const text of LOREM) {
            const para = bodyBox.textBody.addParagraph();
            para.lineSpacing = { type: TextSpacingType.Points, value: 21 };
            para.horizontalAlignment = HorizontalAlignmentType.Left;
            const run = para.addTextPart(text);
            run.font.fontName = 'Calibri (Body)';
            run.font.fontSize = 15;
        }
    }

    // =====================================================================
    // SLIDE 3: Two Content layout — image with caption text
    // =====================================================================
    const slide3 = presentation.slides.add({ layout: SlideLayoutType.Blank });

    const titleBox3 = slide3.shapes.addTextBox({
        bounds: {
            x: 0.77 * PT,
            y: 0.32 * PT,
            width: 7.96 * PT,
            height: 0.99 * PT
        },
        name: 'Title'
    });
    const titleRun3 = titleBox3.textBody.addParagraph().addTextPart('Slide with Image');
    if (titleRun3) {
        titleRun3.font.fontName = 'Helvetica CE 35 Thin';
        titleRun3.font.fontSize = 40;
    }

    // Caption / description text (right side, 16pt Helvetica CE 35 Thin)
    const CAPTION: string[] = [
        'Lorem ipsum dolor sit amet, lacus amet amet ultricies. Quisque mi venenatis morbi libero, orci dis, mi ut et class porta, massa ligula magna enim, aliquam orci vestibulum tempus.',
        'Turpis facilisis vitae consequat, cum a a, turpis dui consequat massa in dolor per, felis non amet.',
        'Auctor eleifend in omnis elit vestibulum, donec non elementum tellus est mauris, id aliquam, at lacus, arcu pretium proin lacus dolor et. Eu tortor, vel ultrices amet dignissim mauris vehicula.'
    ];

    const captionBox = slide3.shapes.addTextBox({
        bounds: {
            x: 8.03 * PT,
            y: 1.96 * PT,
            width: 4.39 * PT,
            height: 4.53 * PT
        },
        name: 'Caption'
    });
    if (captionBox.textBody) {
        for (const text of CAPTION) {
            const para = captionBox.textBody.addParagraph();
            para.horizontalAlignment = HorizontalAlignmentType.Left;
            const run = para.addTextPart(text);
            run.font.fontName = 'Helvetica CE 35 Thin';
            run.font.fontSize = 16;
        }
    }

    // Fetch and add the picture.
    const cycleLogo: Uint8Array = await fetchBytes(IMAGE_URL1);
    slide3.shapes.addPicture({
        data: cycleLogo,
        name: 'TabletPicture',
        bounds: {
            x: 0.81 * PT,
            y: 1.96 * PT,
            width: 6.63 * PT,
            height: 4.43 * PT
        }
    });

    // =====================================================================
    // SLIDE 4: Two Content layout — table with header + data rows
    // =====================================================================
    const slide4 = presentation.slides.add({ layout: SlideLayoutType.Blank });

    const titleBox4 = slide4.shapes.addTextBox({
        bounds: {
            x: 0.77 * PT,
            y: 0.32 * PT,
            width: 7.96 * PT,
            height: 0.99 * PT
        },
        name: 'Title'
    });
    const titleRun4 = titleBox4.textBody.addParagraph().addTextPart('Slide with Table');
    if (titleRun4) {
        titleRun4.font.fontName = 'Helvetica CE 35 Thin';
        titleRun4.font.fontSize = 40;
    }

    // Add a 6x6 table.
    const table = slide4.shapes.addTable({
        rows: 6,
        columns: 6,
        bounds: {
            x: 0.81 * PT,
            y: 1.54 * PT,
            width: 11.43 * PT,
            height: 3.8 * PT
        },
        title: 'Table 1',
        rowHeights: [0.85, 0.42, 0.85, 0.85, 0.85, 0.85].map((h) => h * PT)
    });

    const TABLE_DATA: string[][] = [
        ['1', 'New Orleans Cajun Delights', 'Shelley Burke', 'P.O. Box 78934', 'New Orleans', 'USA'],
        ['2', "Cooperativa de Quesos 'Las Cabras", 'Antonio del Valle Saavedra', 'Calle del Rosal 4', 'Oviedo', 'Spain'],
        ['3', 'Mayumi', 'Mayumi Ohno', '92 Setsuko Chuo-ku', 'Osaka', 'Japan'],
        ['4', 'Pavlova, Ltd.', 'Ian Devling', '74 Rose St. Moonie Ponds', 'Melbourne', 'Australia'],
        ['5', 'Specialty Biscuits, Ltd.', 'Peter Wilson', "29 King's Way", 'Manchester', 'UK']
    ];
    const HEADER: string[] = ['ID', 'Company Name', 'Contact Name', 'Address', 'City', 'Country'];

    const put = (row: number, col: number, text: string, bold?: boolean): void => {
        const cell = table.getCell(row, col);
        cell.setDirectCellProperties({ anchor: 'ctr' }); // vertical center
        const cellBody = cell.textBody;
        if (cellBody) {
            const para = cellBody.paragraphs.length > 0 ? cellBody.paragraphs[0] : cellBody.addParagraph();
            para.horizontalAlignment = HorizontalAlignmentType.Center;
            const run = para.addTextPart(text);
            run.font.bold = bold === true;
        }
    };

    for (let c = 0; c < 6; c++) {
        put(0, c, HEADER[c], true); // bold header row
    }
    for (let r = 0; r < 5; r++) {
        for (let c = 0; c < 6; c++) {
            put(r + 1, c, TABLE_DATA[r][c]); // data rows
        }
    }

    // =====================================================================
    // Save & Download
    // =====================================================================
    await presentation.save('Slide.pptx');
}

// Initialize the button and attach click handler
(window as any).default = (): void => {
    loadCultureFiles();
    const button: Button = new Button();
    button.appendTo('#slideBtn');
    button.element.onclick = (): void => {
        createAndDownloadSlidePresentation();
    };
};