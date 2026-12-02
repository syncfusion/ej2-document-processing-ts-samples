import { loadCultureFiles } from '../common/culture-loader';
import { Button } from '@syncfusion/ej2-buttons';
import { PdfDocument, PdfPageSettings, PdfMargins, PdfPage, PdfBrush, PdfPen, PdfStringFormat, PdfTextDirection, PdfTextAlignment,
    PdfVerticalAlignment, PdfTrueTypeFont, PdfStandardFont, PdfFontFamily, PdfFontStyle, PdfTextBoxField, PdfButtonField, PdfFreeTextAnnotation } from '@syncfusion/ej2-pdf';
interface Language {
    name: string;
    font: string;
    rtl: boolean;
    text: string;
}
const FONT_URL: string = 'https://document.syncfusion.com/content/pdf-resources/';
const languages: Language[] = [
    {
        name: 'Arabic',
        font: 'noto-sans-arabic-regular.ttf',
        rtl: true,
        text: 'مرحبا بالعالم - نص تجريبي باللغة العربية'
    },
    {
        name: 'Telugu',
        font: 'noto-sans-telugu-regular.ttf',
        rtl: false,
        text: 'హలో ప్రపంచం - తెలుగు భాషలో నమూనా వచనం'
    },
    {
        name: 'Punjabi',
        font: 'noto-sans-gurmukhi-regular.ttf',
        rtl: false,
        text: 'ਸਤਿ ਸ੍ਰੀ ਅਕਾਲ ਦੁਨੀਆਂ - ਪੰਜਾਬੀ ਵਿੱਚ ਨਮੂਨਾ ਟੈਕਸਟ'
    },
    {
        name: 'Urdu',
        font: 'noto-naskh-arabic-regular.ttf',
        rtl: true,
        text: 'ہیلو دنیا - اردو زبان میں نمونہ متن'
    },
    {
        name: 'Kannada',
        font: 'noto-sans-kannada-regular.ttf',
        rtl: false,
        text: 'ನಮಸ್ಕಾರ ಪ್ರಪಂಚ - ಕನ್ನಡದಲ್ಲಿ ಮಾದರಿ ಪಠ್ಯ'
    },
    {
        name: 'Odia',
        font: 'noto-sans-oriya-regular.ttf',
        rtl: false,
        text: 'ନମସ୍କାର ଦୁନିଆ - ଓଡ଼ିଆ ଭାଷାରେ ନମୁନା ପାଠ୍ୟ'
    },
    {
        name: 'Persian',
        font: 'noto-naskh-arabic-regular.ttf',
        rtl: true,
        text: 'سلام دنیا - متن نمونه به زبان فارسی'
    },
    {
        name: 'Malayalam',
        font: 'noto-sans-malayalam-regular.ttf',
        rtl: false,
        text: 'ഹലോ ലോകം - മലയാളത്തിലെ സാമ്പിൾ വാചകം'
    },
    {
        name: 'Hebrew',
        font: 'noto-sans-hebrew-regular.ttf',
        rtl: true,
        text: 'שלום עולם - טקסט לדוגמה בעברית'
    },
    {
        name: 'Hindi',
        font: 'noto-sans-devanagari-regular.ttf',
        rtl: false,
        text: 'नमस्ते दुनिया - हिंदी में नमूना पाठ'
    },
    {
        name: 'Gujarati',
        font: 'noto-sans-gujarati-regular.ttf',
        rtl: false,
        text: 'નમસ્તે દુનિયા - ગુજરાતીમાં નમૂના લખાણ'
    },
    {
        name: 'Thai',
        font: 'noto-sans-thai-regular.ttf',
        rtl: false,
        text: 'สวัสดีชาวโลก - ตัวอย่างข้อความภาษาไทย'
    },
    {
        name: 'Marathi',
        font: 'noto-sans-devanagari-regular.ttf',
        rtl: false,
        text: 'नमस्कार जग - मराठीतील नमुना मजकूर'
    },
    {
        name: 'Tamil',
        font: 'noto-sans-tamil-regular.ttf',
        rtl: false,
        text: 'வணக்கம் உலகம் - தமிழில் மாதிரி உரை'
    },
    {
        name: 'Khmer',
        font: 'noto-sans-khmer-regular.ttf',
        rtl: false,
        text: 'សួស្តីពិភពលោក - គំរូអត្ថបទជាភាសាខ្មែរ'
    },
    {
        name: 'Bengali',
        font: 'noto-sans-bengali-regular.ttf',
        rtl: false,
        text: 'হ্যালো বিশ্ব - বাংলা ভাষায় নমুনা পাঠ্য'
    },
    {
        name: 'Sinhala',
        font: 'noto-sans-sinhala-regular.ttf',
        rtl: false,
        text: 'හෙලෝ ලෝකය - සිංහලෙන් ආදර්ශ පාඨය'
    },
    {
        name: 'Myanmar',
        font: 'noto-sans-myanmar-regular.ttf',
        rtl: false,
        text: 'မင်္ဂလာပါကမ္ဘာလောက - မြန်မာဘာသာစကား နမူနာစာသား'
    }
];
const pageMargin: number = 14;
const bodyFontSize: number = 14;
function renderSinglePage(pdf: PdfDocument, fonts: Map<string, PdfTrueTypeFont>): void {
    // Add a new page with predefined margins to the PDF document
    const page: PdfPage = pdf.addPage(createPageSettings());
    // Get the graphics context of the created page for drawing operations
    const g = page.graphics;
    // Get the client width of the page
    const pageWidth: number = g.clientSize.width;
    // Get the client height of the page
    const pageHeight: number = g.clientSize.height;
    // Define the pen for drawing card borders
    const borderPen = new PdfPen({ r: 200, g: 210, b: 225 }, 0.8);
    // Define the primary color brush for headings and titles
    const primaryBrush = new PdfBrush({ r: 15, g: 76, b: 129 });
    // Define the dark brush for body text rendering
    const textBrush = new PdfBrush({ r: 33, g: 33, b: 33 });
    // Define the muted brush for subtitle and footer text
    const subTitleBrush = new PdfBrush({ r: 100, g: 110, b: 120 });
    // Define the background brush for language cards
    const cardBgBrush = new PdfBrush({ r: 247, g: 249, b: 252 });
    // Define the standard bold font for the main document title
    const titleFont: PdfStandardFont = new PdfStandardFont(PdfFontFamily.helvetica, 17, PdfFontStyle.bold);
    // Define the standard font for the subtitle
    const subTitleFont: PdfStandardFont = new PdfStandardFont(PdfFontFamily.helvetica, 10, PdfFontStyle.regular);
    // Define centered alignment format for title and subtitle text
    const centerFormat: PdfStringFormat = new PdfStringFormat(PdfTextAlignment.center, PdfVerticalAlignment.middle);
    // Draw the main document title centered at the top
    g.drawString('Complex Script and Multilingual Text Rendering in PDF', titleFont, { x: 0, y: 4, width: pageWidth, height: 24 }, primaryBrush, centerFormat);
    // Draw the document subtitle below the main title
    g.drawString('Unicode | RTL | Indic | Southeast Asian Scripts', subTitleFont, { x: 0, y: 30, width: pageWidth, height: 18 }, subTitleBrush, centerFormat);
    // Set the number of grid columns
    const numCols: number = 3;
    // Set the number of grid rows
    const numRows: number = 6;
    // Set the horizontal gap between cards
    const colGap: number = 6;
    // Set the vertical gap between cards
    const rowGap: number = 6;
    // Set the vertical start position for the language grid
    const gridY: number = 62;
    // Set the height of the interactive form fields
    const fieldHeight: number = 34;
    // Set the height of the footer section
    const footerHeight: number = 18;
    // Calculate the vertical position of the footer
    const footerY: number = pageHeight - footerHeight;
    // Calculate the vertical position for interactive form field controls
    const controlsY: number = footerY - 14 - fieldHeight;
    // Calculate the vertical position for the section title
    const interactionY: number = controlsY - 20;
    // Calculate the bottom boundary of the language card grid
    const gridBottom: number = interactionY - 12;
    // Calculate the width of each card based on available page width and gaps
    const cardWidth: number = (pageWidth - (colGap * (numCols - 1))) / numCols;
    // Calculate the height of each card to proportionally fill the grid space
    const cardHeight: number = (gridBottom - gridY - (rowGap * (numRows - 1))) / numRows;
    // Define the bold standard font for language names
    const langTitleFont: PdfStandardFont = new PdfStandardFont(PdfFontFamily.helvetica, 11, PdfFontStyle.bold);
    // Create text format configured for left-to-right complex script text
    const ltrFormat: PdfStringFormat = createTextFormat(false);
    // Create text format configured for right-to-left complex script text
    const rtlFormat: PdfStringFormat = createTextFormat(true);
    // Filter all left-to-right languages
    const ltrLanguages: Language[] = languages.filter((l: Language) => !l.rtl);
    // Filter all right-to-left languages
    const rtlLanguages: Language[] = languages.filter((l: Language) => l.rtl);
    // Initialize an array to hold the ordered languages for grid layout
    const ordered: Language[] = [];
    // Populate the ordered list placing LTR languages in columns 1 and 2 and RTL languages in column 3
    for (let r: number = 0; r < numRows; r++) {
        // Add first left-to-right language for the row
        ordered.push(ltrLanguages[r * 2]);
        // Add second left-to-right language for the row
        ordered.push(ltrLanguages[r * 2 + 1]);
        // Add right-to-left language for the third column if available
        if (r < rtlLanguages.length) {
            ordered.push(rtlLanguages[r]);
        }
    }
    // Iterate through the ordered languages to draw each language card
    ordered.forEach((lang: Language, index: number) => {
        if (!lang) {
            return;
        }
        // Calculate current grid row index
        const row: number = Math.floor(index / numCols);
        // Calculate current grid column index
        const col: number = index % numCols;
        // Calculate the horizontal position of the card
        const x: number = col * (cardWidth + colGap);
        // Calculate the vertical position of the card
        const y: number = gridY + (row * (cardHeight + rowGap));
        // Draw the background rectangle and border for the card
        g.drawRectangle({ x, y, width: cardWidth, height: cardHeight }, borderPen, cardBgBrush);
        // Draw the language name inside the card
        g.drawString(lang.name, langTitleFont, { x: x + 8, y: y + 6, width: cardWidth - 16, height: 16 }, primaryBrush);
        // Retrieve the TrueType font matching the language from the loaded font cache
        const langFont: PdfTrueTypeFont = fonts.get(lang.font) as PdfTrueTypeFont;
        // Draw the multilingual text with complex script and directionality support
        g.drawString(lang.text, langFont, { x: x + 8, y: y + 26, width: cardWidth - 16, height: cardHeight - 28 }, textBrush, lang.rtl ? rtlFormat : ltrFormat);
    });
    // Define the font for the interactive section header
    const sectionTitleFont: PdfStandardFont = new PdfStandardFont(PdfFontFamily.helvetica, 10, PdfFontStyle.bold);
    // Draw the section header for the interactive form fields and annotation
    g.drawString('Interactive Form Fields & FreeText Annotation (Complex Script):', sectionTitleFont, { x: 0, y: interactionY, width: pageWidth, height: 16 }, primaryBrush);
    // Retrieve the Tamil TrueType font for form fields
    const tamilFont: PdfTrueTypeFont = fonts.get('noto-sans-tamil-regular.ttf') as PdfTrueTypeFont;
    // Retrieve the Devanagari TrueType font for the annotation
    const hindiFont: PdfTrueTypeFont = fonts.get('noto-sans-devanagari-regular.ttf') as PdfTrueTypeFont;
    // Disable default appearance so custom TrueType fonts and colors are respected
    pdf.form.setDefaultAppearance(false);
    // Create an interactive text box field with Tamil script support
    const textBox: PdfTextBoxField = new PdfTextBoxField(page, 'TamilTextBox', { x: 0, y: controlsY, width: cardWidth, height: fieldHeight });
    // Assign initial Tamil text value to the text box
    textBox.text = 'தமிழ் உரைப்பெட்டி';
    // Set the TrueType font supporting Tamil glyphs
    textBox.font = tamilFont;
    // Enable complex script shaping for the text box field
    textBox.complexScript = true;
    // Set the border color of the text box
    textBox.borderColor = { r: 180, g: 190, b: 205 };
    // Add the text box field to the PDF document form collection
    pdf.form.add(textBox);
    // Create an interactive button field with Tamil script support
    const button: PdfButtonField = new PdfButtonField(page, 'TamilButton', { x: cardWidth + colGap, y: controlsY, width: cardWidth, height: fieldHeight });
    // Assign Tamil text caption to the button
    button.text = 'தமிழ் பொத்தான்';
    // Set the TrueType font supporting Tamil glyphs
    button.font = tamilFont;
    // Enable complex script shaping for the button field
    button.complexScript = true;
    // Set background color for the button
    button.backColor = { r: 235, g: 242, b: 250 };
    // Set border color for the button
    button.borderColor = { r: 180, g: 190, b: 205 };
    // Add the button field to the PDF document form collection
    pdf.form.add(button);
    // Create a free-text annotation with Hindi Devanagari script support
    const annotation: PdfFreeTextAnnotation = new PdfFreeTextAnnotation({ x: (cardWidth + colGap) * 2, y: controlsY, width: cardWidth, height: fieldHeight });
    // Set the Hindi text content for the annotation
    annotation.text = 'नमस्ते मुक्त-पाठ टिप्पणी';
    // Set the TrueType font supporting Devanagari glyphs
    annotation.font = hindiFont;
    // Enable complex script shaping for the free-text annotation
    annotation.complexScript = true;
    // Set border color for the annotation
    annotation.borderColor = { r: 180, g: 190, b: 205 };
    // Enable custom appearance generation for the annotation
    annotation.setAppearance(true);
    // Add the annotation to the page annotations collection
    page.annotations.add(annotation);
    // Define the standard font for the footer note
    const footerFont: PdfStandardFont = new PdfStandardFont(PdfFontFamily.helvetica, 9, PdfFontStyle.regular);
    // Draw the footer note centered at the bottom of the page
    g.drawString('Generated using Syncfusion EJ2 PDF', footerFont, { x: 0, y: footerY, width: pageWidth, height: footerHeight }, subTitleBrush, centerFormat);
}
function createPageSettings(): PdfPageSettings {
    return new PdfPageSettings({ margins: new PdfMargins(pageMargin) });
}
function createTextFormat(rtl: boolean): PdfStringFormat {
    const format: PdfStringFormat = new PdfStringFormat(rtl ? PdfTextAlignment.right : PdfTextAlignment.left);
    format.complexScript = true;
    format.lineSpacing = 3;
    if (rtl) {
        format.textDirection = PdfTextDirection.rightToLeft;
    }
    return format;
}
async function fetchAsUint8Array(url: string): Promise<Uint8Array> {
    const res: Response = await fetch(url, { cache: 'no-cache' });
    if (!res.ok) {
        throw new Error(`Failed to fetch ${url}: ${res.status} ${res.statusText}`);
    }
    return new Uint8Array(await res.arrayBuffer());
}
async function loadFonts(): Promise<Map<string, PdfTrueTypeFont>> {
    const uniqueFonts: string[] = Array.from(new Set(languages.map((language: Language) => language.font)));
    const results: Uint8Array[] = await Promise.all(
        uniqueFonts.map((font: string) => fetchAsUint8Array(FONT_URL + font))
    );
    const fonts: Map<string, PdfTrueTypeFont> = new Map<string, PdfTrueTypeFont>();
    uniqueFonts.forEach((font: string, index: number) => {
        fonts.set(font, new PdfTrueTypeFont(results[index], bodyFontSize));
    });
    return fonts;
}
(window as any).default = (): void => {
    loadCultureFiles();
    const btn: Button = new Button({}, '#normalbtn');
    btn.element.onclick = createPdf;
    (window as any).createPdf = createPdf;
    async function createPdf(): Promise<void> {
        const button: HTMLButtonElement = btn.element as HTMLButtonElement;
        button.disabled = true;
        let pdf: PdfDocument | null = null;
        try {
            const fonts: Map<string, PdfTrueTypeFont> = await loadFonts();
            pdf = new PdfDocument();
            renderSinglePage(pdf, fonts);
            pdf.save('MultilingualText.pdf');
        } catch (error) {
            console.error(error);
            alert('PDF generation failed: ' + (error as Error).message);
        } finally {
            if (pdf) {
                pdf.destroy();
            }
            button.disabled = false;
        }
    }
};
