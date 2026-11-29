import { loadCultureFiles } from '../common/culture-loader';
import { Button } from '@syncfusion/ej2-buttons';
import { PdfBitmap, PdfBrush, PdfDocument, PdfFontFamily, PdfFontStyle, PdfPage, PdfPageTemplateElement, PdfPen, PdfStandardFont, PdfStringFormat, PdfTextAlignment, PdfVerticalAlignment, Rectangle } from '@syncfusion/ej2-pdf';

interface ContentLine {
    type: string;
    text: string;
}

// Get client bounds from page settings
function getClientBounds(page: PdfPage): Rectangle {
    const bounds: number[] = page._getActualBounds(page._pageSettings);
    return { x: bounds[0], y: bounds[1], width: bounds[2], height: bounds[3] };
}

// Fetch text content from URL
async function fetchTextContent(filePath: string): Promise<string> {
    const response: Response = await fetch(filePath, { cache: 'no-cache' });
    if (!response.ok) {
        throw new Error(`Failed to load text from ${filePath}: ${response.status} ${response.statusText}`);
    }
    return response.text();
}

// Fetch image from URL and convert to Uint8Array
async function fetchImageAsUint8Array(imagePath: string): Promise<Uint8Array> {
    const response: Response = await fetch(imagePath, { cache: 'no-cache' });
    if (!response.ok) {
        throw new Error(`Failed to load image from ${imagePath}: ${response.status} ${response.statusText}`);
    }
    return new Uint8Array(await response.arrayBuffer());
}

// Parse pages and content lines from text
function parsePages(content: string): ContentLine[][] {
    return content
        .split('[PAGE]')
        .map((part: string): string => part.trim())
        .filter((part: string): boolean => part.length > 0)
        .map((part: string): ContentLine[] => part.split(/\r?\n/)
            .map((line: string): string => line.trim())
            .filter((line: string): boolean => line.length > 0)
            .map((line: string): ContentLine => {
                const match: RegExpMatchArray | null = line.match(/^\[([A-Z_]+)\](.*)$/);
                return match ? { type: match[1], text: match[2].trim() } : { type: 'BODY', text: line };
            }));
}

(window as any).default = (): void => {
    loadCultureFiles();
    const button: Button = new Button();
    button.appendTo('#successbtn');

    button.element.onclick = async (): Promise<void> => {
        const document: PdfDocument = new PdfDocument();
        try {
            // ===== Load Resources =====
            const imageBytes: Uint8Array = await fetchImageAsUint8Array('https://document.syncfusion.com/content/pdf-resources/Organized_work.png');
            const content: string = await fetchTextContent('https://document.syncfusion.com/content/pdf-resources/Organized_work.txt');
            const pageSections: ContentLine[][] = parsePages(content);
            document.setDocumentInformation({
                title: 'Effective Work Planning',
                author: 'Documentation Team',
                subject: 'Strategies for planning, coordination, and continuous improvement',
                keywords: 'planning, coordination, quality, risk, improvement',
                creator: 'PDF Header and Footer Sample',
                producer: 'PDF Document Generator',
                language: 'en-us'
            });

            // ===== Setup Page Dimensions =====
            const firstPage: PdfPage = document.addPage();
            const pageBounds: Rectangle = getClientBounds(firstPage);
            const pageWidth: number = pageBounds.width;
            const pageHeight: number = pageBounds.height;
            const headerHeight: number = 72;
            const footerHeight: number = 42;

            // ===== Define Color Brushes and Pens =====
            const navyBrush: PdfBrush = new PdfBrush({ r: 28, g: 53, b: 86 });
            const blueBrush: PdfBrush = new PdfBrush({ r: 35, g: 65, b: 110 });
            const orangeBrush: PdfBrush = new PdfBrush({ r: 232, g: 142, b: 45 });
            const pageBrush: PdfBrush = new PdfBrush({ r: 239, g: 244, b: 249 });
            const whiteBrush: PdfBrush = new PdfBrush({ r: 255, g: 255, b: 255 });
            const blackBrush: PdfBrush = new PdfBrush({ r: 25, g: 35, b: 45 });
            const grayBrush: PdfBrush = new PdfBrush({ r: 85, g: 95, b: 105 });
            const lightBlueBrush: PdfBrush = new PdfBrush({ r: 230, g: 238, b: 247 });
            const whitePen: PdfPen = new PdfPen({ r: 255, g: 255, b: 255 }, 1);
            const bluePen: PdfPen = new PdfPen({ r: 35, g: 65, b: 110 }, 1);

            // ===== Create Header Template =====
            const header: PdfPageTemplateElement = new PdfPageTemplateElement({ width: pageWidth, height: headerHeight });
            const headerTitleFont: PdfStandardFont = new PdfStandardFont(PdfFontFamily.helvetica, 15, PdfFontStyle.bold);
            const headerSubtitleFont: PdfStandardFont = new PdfStandardFont(PdfFontFamily.helvetica, 8);
            const headerFormat: PdfStringFormat = new PdfStringFormat();
            headerFormat.alignment = PdfTextAlignment.left;
            headerFormat.lineAlignment = PdfVerticalAlignment.middle;

            header.graphics.drawRectangle({ x: 0, y: 0, width: pageWidth, height: headerHeight }, navyBrush);
            header.graphics.drawRectangle({ x: pageWidth - 112, y: 0, width: 112, height: headerHeight }, orangeBrush);
            header.graphics.drawImage(new PdfBitmap(imageBytes), { x: pageWidth - 91, y: 7, width: 58, height: 58 });
            header.graphics.drawString('Effective Work Planning', headerTitleFont, { x: 28, y: 13, width: pageWidth - 165, height: 24 }, whiteBrush, headerFormat);
            header.graphics.drawString('Strategies for Planning, Coordination, and Continuous Improvement', headerSubtitleFont, { x: 28, y: 39, width: pageWidth - 165, height: 15 }, new PdfBrush({ r: 205, g: 218, b: 232 }), headerFormat);
            header.graphics.drawLine(whitePen, { x: 28, y: headerHeight - 8 }, { x: pageWidth - 135, y: headerHeight - 8 });
            document.template.top = { template: header };

            // ===== Create Pages for Each Content Section =====
            const pages: PdfPage[] = [firstPage];
            for (let i: number = 1; i < pageSections.length; i++) {
                pages.push(document.addPage());
            }

            // ===== Define Fonts and Formats =====
            const footerFont: PdfStandardFont = new PdfStandardFont(PdfFontFamily.helvetica, 8);
            const pageNumberFormat: PdfStringFormat = new PdfStringFormat();
            pageNumberFormat.alignment = PdfTextAlignment.right;
            pageNumberFormat.lineAlignment = PdfVerticalAlignment.middle;

            const sectionFont: PdfStandardFont = new PdfStandardFont(PdfFontFamily.helvetica, 8, PdfFontStyle.bold);
            const bodyFont: PdfStandardFont = new PdfStandardFont(PdfFontFamily.helvetica, 10);
            const boldFont: PdfStandardFont = new PdfStandardFont(PdfFontFamily.helvetica, 10, PdfFontStyle.bold);
            const italicFont: PdfStandardFont = new PdfStandardFont(PdfFontFamily.helvetica, 10, PdfFontStyle.italic);
            const underlineFont: PdfStandardFont = new PdfStandardFont(PdfFontFamily.helvetica, 10, PdfFontStyle.underline);
            const pageTitleFont: PdfStandardFont = new PdfStandardFont(PdfFontFamily.helvetica, 17, PdfFontStyle.bold);
            const headingFont: PdfStandardFont = new PdfStandardFont(PdfFontFamily.helvetica, 12, PdfFontStyle.bold);
            const checkpointFont: PdfStandardFont = new PdfStandardFont(PdfFontFamily.helvetica, 9, PdfFontStyle.italic);
            const pageIndexFont: PdfStandardFont = new PdfStandardFont(PdfFontFamily.helvetica, 12, PdfFontStyle.bold);
            const bodyFormat: PdfStringFormat = new PdfStringFormat();
            bodyFormat.alignment = PdfTextAlignment.justify;
            const leftFormat: PdfStringFormat = new PdfStringFormat(PdfTextAlignment.left);

            // ===== Draw Page Layouts and Footers =====
            pages.forEach((currentPage: PdfPage, pageIndex: number): void => {
                const graphics = currentPage.graphics;
                const clientWidth: number = graphics.clientSize.width;
                const clientHeight: number = graphics.clientSize.height;
                const footerY: number = clientHeight - footerHeight;

                graphics.drawRectangle({ x: 0, y: 0, width: clientWidth, height: clientHeight }, pageBrush);
                graphics.drawRectangle({ x: 20, y: 12, width: clientWidth - 40, height: footerY - 18 }, whiteBrush);
                graphics.drawRectangle({ x: 20, y: 12, width: 9, height: footerY - 18 }, navyBrush);
                graphics.drawRectangle({ x: clientWidth - 76, y: 12, width: 56, height: 25 }, orangeBrush);
                graphics.drawString(`0${pageIndex + 1}`, pageIndexFont, { x: clientWidth - 66, y: 16, width: 36, height: 15 }, whiteBrush, leftFormat);

                graphics.drawRectangle({ x: 0, y: footerY, width: clientWidth, height: footerHeight }, navyBrush);
                graphics.drawRectangle({ x: 0, y: footerY, width: 10, height: footerHeight }, orangeBrush);
                graphics.drawString('Effective Work Planning', footerFont, { x: 25, y: footerY + 12, width: 190, height: 18 }, whiteBrush);
                graphics.drawString(`Page ${pageIndex + 1} of ${pages.length}`, footerFont, { x: clientWidth - 125, y: footerY + 12, width: 100, height: 18 }, whiteBrush, pageNumberFormat);
            });

            // ===== Render Content on Each Page =====
            pageSections.forEach((lines: ContentLine[], pageIndex: number): void => {
                const currentPage: PdfPage = pages[pageIndex];
                const contentX: number = 47;
                const contentWidth: number = pageWidth - 94;
                let y: number = 24;

                currentPage.graphics.drawRectangle({ x: contentX, y, width: 92, height: 18 }, orangeBrush);
                currentPage.graphics.drawString(`SECTION ${pageIndex + 1}`, sectionFont, { x: contentX + 8, y: y + 3, width: 76, height: 12 }, whiteBrush, leftFormat);
                y += 31;

                // Process and render each content line with appropriate styling
                lines.forEach((line: ContentLine): void => {
                    let font: PdfStandardFont = bodyFont;
                    let brush: PdfBrush = blackBrush;
                    let height: number = 38;
                    let spacing: number = 7;
                    let format: PdfStringFormat = bodyFormat;

                    // Determine styling based on content type
                    switch (line.type) {
                        case 'PAGE_TITLE':
                            font = pageTitleFont; brush = blueBrush; height = 30; spacing = 10; format = leftFormat;
                            break;
                        case 'HEADING':
                            font = headingFont; brush = blueBrush; height = 23; spacing = 5; format = leftFormat;
                            break;
                        case 'BOLD':
                            font = boldFont; height = 30;
                            break;
                        case 'ITALIC':
                            font = italicFont; brush = grayBrush; height = 30;
                            break;
                        case 'UNDERLINE':
                            font = underlineFont; height = 30;
                            break;
                        case 'INTRO':
                            font = italicFont; brush = grayBrush; height = 42; spacing = 11;
                            break;
                        case 'CHECKPOINT':
                            font = checkpointFont; brush = blueBrush; height = 45; spacing = 10;
                            break;
                        default:
                            height = 42;
                    }

                    // Render content with special styling for specific types
                    if (line.type === 'HEADING') {
                        currentPage.graphics.drawRectangle({ x: contentX, y: y + 2, width: 4, height: height - 4 }, orangeBrush);
                        currentPage.graphics.drawString(line.text, font, { x: contentX + 12, y, width: contentWidth - 12, height }, brush, format);
                    } else if (line.type === 'CHECKPOINT') {
                        currentPage.graphics.drawRectangle({ x: contentX, y, width: contentWidth, height }, lightBlueBrush);
                        currentPage.graphics.drawLine(new PdfPen({ r: 35, g: 65, b: 110 }, 3), { x: contentX, y }, { x: contentX, y: y + height });
                        currentPage.graphics.drawString(line.text, font, { x: contentX + 13, y: y + 6, width: contentWidth - 26, height: height - 12 }, brush, format);
                    } else if (line.type === 'BOLD') {
                        currentPage.graphics.drawRectangle({ x: contentX, y, width: contentWidth, height }, new PdfBrush({ r: 250, g: 244, b: 232 }));
                        currentPage.graphics.drawString(line.text, font, { x: contentX + 11, y: y + 4, width: contentWidth - 22, height: height - 8 }, brush, format);
                    } else {
                        currentPage.graphics.drawString(line.text, font, { x: contentX, y, width: contentWidth, height }, brush, format);
                    }

                    y += height + spacing;
                });

                const separatorY: number = currentPage.graphics.clientSize.height - footerHeight - 18;
                currentPage.graphics.drawLine(bluePen, { x: contentX, y: separatorY }, { x: currentPage.graphics.clientSize.width - 47, y: separatorY });
            });

            // Save and finalize
            document.save('HeadersAndFooters.pdf');
        } catch (error) {
            console.error('Failed to generate the report PDF:', error);
        } finally {
            document.destroy();
        }
    };
};
