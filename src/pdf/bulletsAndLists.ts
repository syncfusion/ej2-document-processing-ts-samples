import { loadCultureFiles } from '../common/culture-loader';
import { Button } from '@syncfusion/ej2-buttons';
import { PdfBitmap, PdfBrush, PdfDocument, PdfFontFamily, PdfFontStyle, PdfListItemCollection, PdfNumberStyle, PdfOrderedList, PdfPen, PdfStringFormat, PdfUnorderedList, PdfUnorderedListStyle } from '@syncfusion/ej2-pdf';

// Fetch image from URL and convert to Uint8Array
const fetchImageAsUint8Array = async (url: string): Promise<Uint8Array> => {
    const response: Response = await fetch(url);
    if (!response.ok) {
        throw new Error(`Failed to fetch the image from ${url}: ${response.status} ${response.statusText}`);
    }
    const arrayBuffer: ArrayBuffer = await response.arrayBuffer();
    return new Uint8Array(arrayBuffer);
};
(window as any).default = (): void => {
    loadCultureFiles();
    const button: Button = new Button();
    button.appendTo('#successbtn');
    button.element.onclick = async (): Promise<void> => {
        button.disabled = true;
        const pdf: PdfDocument = new PdfDocument();
        try {
            const page = pdf.addPage();
            const pageWidth: number = page.graphics.clientSize.width;
            const pageHeight: number = page.graphics.clientSize.height;
            const contentWidth: number = pageWidth - 70;

            // ===== Font Definitions =====
            const titleFont = pdf.embedFont(PdfFontFamily.helvetica, 20, PdfFontStyle.bold);
            const subtitleFont = pdf.embedFont(PdfFontFamily.helvetica, 10, PdfFontStyle.regular);
            const sectionFont = pdf.embedFont(PdfFontFamily.helvetica, 12, PdfFontStyle.bold);
            const listFont = pdf.embedFont(PdfFontFamily.helvetica, 10, PdfFontStyle.regular);
            const nestedListFont = pdf.embedFont(PdfFontFamily.helvetica, 9, PdfFontStyle.italic);
            const badgeFont = pdf.embedFont(PdfFontFamily.helvetica, 8, PdfFontStyle.bold);
            const footerFont = pdf.embedFont(PdfFontFamily.helvetica, 8, PdfFontStyle.italic);

            // ===== Brush Definitions =====
            const whiteBrush = new PdfBrush({ r: 255, g: 255, b: 255 });
            const blackBrush = new PdfBrush({ r: 0, g: 0, b: 0 });
            const darkBlueBrush = new PdfBrush({ r: 24, g: 74, b: 124 });
            const tealBrush = new PdfBrush({ r: 0, g: 121, b: 107 });
            const darkGrayBrush = new PdfBrush({ r: 55, g: 55, b: 55 });
            const pageBackgroundBrush = new PdfBrush({ r: 248, g: 251, b: 250 });
            const headerBackgroundBrush = new PdfBrush({ r: 19, g: 78, b: 94 });
            const lightTealBrush = new PdfBrush({ r: 223, g: 242, b: 239 });
            const paleBlueBrush = new PdfBrush({ r: 230, g: 240, b: 248 });
            const footerBackgroundBrush = new PdfBrush({ r: 231, g: 243, b: 241 });
            const decorativeTealBrush = new PdfBrush({ r: 26, g: 148, b: 132 });
            const decorativeBlueBrush = new PdfBrush({ r: 54, g: 116, b: 166 });

            // ===== Pen Definitions =====
            const borderPen = new PdfPen({ r: 195, g: 219, b: 216 }, 0.75);
            const badgePen = new PdfPen({ r: 0, g: 121, b: 107 }, 0.5);

            // ===== Brochure Background =====
            page.graphics.drawRectangle({ x: 0, y: 0, width: pageWidth, height: pageHeight }, undefined, pageBackgroundBrush);
            page.graphics.drawRectangle({ x: 0, y: 0, width: pageWidth, height: 100 }, undefined, headerBackgroundBrush);
            page.graphics.drawRectangle({ x: 0, y: 100, width: 8, height: pageHeight - 100 }, undefined, decorativeTealBrush);
            page.graphics.drawEllipse({ x: pageWidth - 88, y: -28, width: 112, height: 112 }, undefined, decorativeTealBrush);
            page.graphics.drawEllipse({ x: pageWidth - 51, y: 48, width: 46, height: 46 }, undefined, decorativeBlueBrush);
            page.graphics.drawEllipse({ x: pageWidth - 112, y: 63, width: 21, height: 21 }, undefined, lightTealBrush);
            page.graphics.drawRectangle({ x: 8, y: 100, width: pageWidth - 8, height: 4 }, undefined, decorativeTealBrush);

            // ===== Brochure Header Content =====
            page.graphics.drawString('SMART TRAVEL PLANNER', titleFont, { x: 28, y: 22, width: pageWidth - 155, height: 28 }, whiteBrush);
            page.graphics.drawString('Plan with confidence. Pack with purpose. Travel responsibly.', subtitleFont, { x: 29, y: 58, width: pageWidth - 175, height: 20 }, lightTealBrush);

            // ===== Layout Configuration =====
            const listFormat = new PdfStringFormat();
            listFormat.lineSpacing = 4;
            const sectionGap: number = 10;
            const sectionHeadingHeight: number = 24;

            // Helper function to draw section headings with badge and title
            const drawSectionHeading = (sectionNumber: string, sectionTitle: string, y: number, backgroundBrush: PdfBrush): void => {
                page.graphics.drawRoundedRectangle({ x: 25, y: y, width: pageWidth - 50, height: sectionHeadingHeight }, 5, borderPen, backgroundBrush);
                page.graphics.drawRoundedRectangle({ x: 30, y: y + 4, width: 28, height: 16 }, 4, badgePen, tealBrush);
                page.graphics.drawString(sectionNumber, badgeFont, { x: 37, y: y + 7, width: 17, height: 10 }, whiteBrush);
                page.graphics.drawString(sectionTitle, sectionFont, { x: 67, y: y + 5, width: contentWidth - 45, height: 16 }, darkBlueBrush);
            };

            let currentY: number = 120;

            // ===== Section 1: Before You Travel =====
            drawSectionHeading('01', 'Before You Travel', currentY, paleBlueBrush);
            currentY += sectionHeadingHeight + 8;
            const preparationItems = new PdfListItemCollection([
                'Choose the destination and confirm the travel dates.',
                'Prepare a realistic budget for transport, accommodation, food, and activities.',
                'Book transportation and accommodation in advance.',
                'Verify identification documents, permits, and destination requirements.',
                'Create a flexible itinerary and share it with a trusted contact.'
            ]);
            const preparationList = new PdfOrderedList(preparationItems, {
                brush: blackBrush, font: listFont, format: listFormat, indent: 15, textIndent: 10, style: PdfNumberStyle.numeric
            });
            const preparationResult = preparationList.draw(page, { x: 42, y: currentY, width: pageWidth - 72, height: pageHeight - currentY });
            currentY = preparationResult.bounds.y + preparationResult.bounds.height + sectionGap;

            // ===== Section 2: Packing Essentials =====
            drawSectionHeading('02', 'Packing Essentials', currentY, lightTealBrush);
            currentY += sectionHeadingHeight + 8;
            const packingCategories = new PdfListItemCollection(['Travel documents', 'Clothing and personal items', 'Technology and accessories']);
            const packingList = new PdfUnorderedList(packingCategories, {
                brush: blackBrush, font: listFont, format: listFormat, indent: 15, textIndent: 10, style: PdfUnorderedListStyle.disk
            });

            // Create nested list for Travel documents
            const documentList = new PdfUnorderedList(new PdfListItemCollection([
                'Passport, identification card, and required permits',
                'Transportation and accommodation confirmations',
                'Emergency contacts and travel insurance details'
            ]), { brush: darkGrayBrush, font: nestedListFont, format: listFormat, indent: 22, textIndent: 10, style: PdfUnorderedListStyle.circle });
            packingList.items.at(0).subList = documentList;

            // Create nested list for Clothing and personal items
            const clothingList = new PdfUnorderedList(new PdfListItemCollection([
                'Weather-appropriate and comfortable clothing',
                'Reusable water bottle and personal care essentials',
                'Compact first-aid supplies and required medication'
            ]), { brush: darkGrayBrush, font: nestedListFont, format: listFormat, indent: 22, textIndent: 10, style: PdfUnorderedListStyle.circle });
            packingList.items.at(1).subList = clothingList;

            // Create nested list for Technology and accessories
            const technologyList = new PdfUnorderedList(new PdfListItemCollection([
                'Mobile phone, charger, and portable power bank',
                'Universal travel adapter and charging cables',
                'Offline maps, digital tickets, and document backups'
            ]), { brush: darkGrayBrush, font: nestedListFont, format: listFormat, indent: 22, textIndent: 10, style: PdfUnorderedListStyle.circle });
            packingList.items.at(2).subList = technologyList;

            const packingResult = packingList.draw(page, { x: 42, y: currentY, width: pageWidth - 72, height: pageHeight - currentY });
            currentY = packingResult.bounds.y + packingResult.bounds.height + sectionGap;

            // ===== Section 3: Travel Responsibly =====
            drawSectionHeading('03', 'Travel Responsibly', currentY, paleBlueBrush);
            currentY += sectionHeadingHeight + 8;
            const responsibleTravelItems: string[] = [
                'Support local businesses, guides, markets, and community-based experiences.',
                'Carry reusable essentials and avoid unnecessary single-use items.',
                'Respect local customs, public spaces, wildlife, and natural environments.',
                'Use public transportation, shared mobility, or walking whenever practical.'
            ];

            try {
                // Fetch and draw custom marker images for travel items
                const imageData: Uint8Array = await fetchImageAsUint8Array('https://document.syncfusion.com/content/pdf-resources/Travel-Marker.png');
                const markerImage = new PdfBitmap(imageData);
                const markerSize: number = 16;
                const markerX: number = 46;
                const textX: number = 70;
                const itemHeight: number = 25;

                for (let index: number = 0; index < responsibleTravelItems.length; index++) {
                    const item: string = responsibleTravelItems[index];
                    page.graphics.drawImage(markerImage, { x: markerX, y: currentY, width: markerSize, height: markerSize });
                    page.graphics.drawString(item, listFont, { x: textX, y: currentY, width: pageWidth - textX - 24, height: itemHeight }, blackBrush);
                    currentY += itemHeight;
                }
            } catch (error) {
                // Use default marker if custom image fails to load
                console.warn('The custom list marker could not be loaded. The default disk marker will be used.', error);
                const fallbackList = new PdfUnorderedList(new PdfListItemCollection(responsibleTravelItems), {
                    brush: blackBrush, font: listFont, format: listFormat, indent: 18, textIndent: 12, style: PdfUnorderedListStyle.disk
                });
                const fallbackResult = fallbackList.draw(page, { x: 42, y: currentY, width: pageWidth - 72, height: pageHeight - currentY });
                currentY = fallbackResult.bounds.y + fallbackResult.bounds.height;
            }

            // ===== Brochure Footer =====
            page.graphics.drawRectangle({ x: 8, y: pageHeight - 42, width: pageWidth - 8, height: 42 }, undefined, footerBackgroundBrush);
            page.graphics.drawRectangle({ x: 8, y: pageHeight - 42, width: pageWidth - 8, height: 1 }, undefined, decorativeTealBrush);
            page.graphics.drawString('Good planning creates more time for meaningful experiences.', footerFont, { x: 28, y: pageHeight - 27, width: pageWidth - 90, height: 15 }, darkBlueBrush);

            // Save PDF document
            pdf.save('SmartTravelPlanner.pdf');
        } catch (error) {
            console.error('An error occurred while generating the PDF document.', error);
        } finally {
            pdf.destroy();
            button.disabled = false;
        }
    };
};