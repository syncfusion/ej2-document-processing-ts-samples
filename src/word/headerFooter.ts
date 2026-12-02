import { loadCultureFiles } from '../common/culture-loader';
import { Button } from '@syncfusion/ej2-buttons';
import {
    WordDocument, BorderStyle, TabJustification, TabLeader, FieldType, PageNumberStyle,
    Paragraph, Section, ParagraphAlignment, HeaderFooter
} from '@syncfusion/ej2-docx';

type Doc = ReturnType<typeof WordDocument.create>;

const resourceBase: string = 'https://document.syncfusion.com/content/word-resources/';

function fetchBytes(url: string): Promise<Uint8Array> {
    return fetch(url, { cache: 'no-cache' })
        .then((res: Response) => {
            if (!res.ok) {
                throw new Error('Failed to fetch ' + url + ': ' + res.status + ' ' + res.statusText);
            }
            return res.arrayBuffer();
        })
        .then((buf: ArrayBuffer) => new Uint8Array(buf));
}

function insertHeaderFooter(document: Doc, section: Section, header: HeaderFooter, footer: HeaderFooter,
    headerText: string, borderType: BorderStyle, logoBytes: Uint8Array, includeNumPages: boolean = false): void {
    let headerPar: Paragraph;
    const table = header.appendTable();
    table.tableFormat.borders.borderType = borderType;
    table.resetCells(1, 2);
    for (let r = 0; r < table.rows.length; r++) {
        for (let c = 0; c < table.rows[r].cells.length; c++) {
            table.rows[r].cells[c].width = 265;
        }
    }

    // Logo
    headerPar = table.rows[0].cells[0].appendParagraph();
    headerPar.paragraphFormat.afterSpacing = 0;
    const picture = headerPar.appendImage(logoBytes);
    picture.width = 232.5;
    picture.height = 54.75;

    // Address
    headerPar = table.rows[0].cells[1].appendParagraph();
    headerPar.paragraphFormat.afterSpacing = 0;
    let txt = headerPar.appendText('Company Headquarters,\n2501 Aerial Center Parkway,\nSuite 110, Morrisville, NC 27560,\nTEL 1-888-936-8638.');
    txt.characterFormat.fontSize = 12;
    txt.characterFormat.characterSpacing = 1.7;
    headerPar.paragraphFormat.horizontalAlignment = ParagraphAlignment.Right;

    // Header text
    headerPar = header.appendParagraph();
    headerPar.paragraphFormat.horizontalAlignment = ParagraphAlignment.Center;
    txt = headerPar.appendText(headerText);
    txt.characterFormat.characterSpacing = 1.7;

    // Footer
    const footerPar = footer.appendParagraph();
    footerPar.paragraphFormat.tabs.addTab(523, TabJustification.Right, TabLeader.NoLeader);
    footerPar.appendText('Copyright Northwind Inc. 2001 - 2017');
    footerPar.appendText('\tPage ');
    footerPar.appendField('Page', FieldType.Page);
    if (includeNumPages) {
        footerPar.appendText(' of ');
        footerPar.appendField('TotalNumberOfPages', FieldType.NumPages);
    }

    section.pageSetup.restartPageNumbering = true;
    section.pageSetup.pageStartingNumber = 1;
    section.pageSetup.pageNumberStyle = PageNumberStyle.Arabic;
}

function insertFirstPageHeaderFooter(document: Doc, section: Section, logo: Uint8Array): void {
    insertHeaderFooter(document, section, section.headersFooters.firstPageHeader, section.headersFooters.firstPageFooter,
        'First Page Header', BorderStyle.None, logo);
}

function insertOddPageHeaderFooter(document: Doc, section: Section, logo: Uint8Array): void {
    insertHeaderFooter(document, section, section.headersFooters.oddHeader, section.headersFooters.oddFooter,
        'Odd Page Header', BorderStyle.None, logo);
}

function insertEvenPageHeaderFooter(document: Doc, section: Section, logo: Uint8Array): void {
    insertHeaderFooter(document, section, section.headersFooters.evenHeader, section.headersFooters.evenFooter,
        'Even Page Header', BorderStyle.Single, logo, true);
}

(window as any).default = (): void => {
    loadCultureFiles();
    const button: Button = new Button();
    button.appendTo('#wordHeaderFooterBtn');
    const firstPageCheckbox = document.getElementById('differentFirstPage') as HTMLInputElement;
    const oddEvenCheckbox = document.getElementById('differentOddEvenPages') as HTMLInputElement;
    button.element.onclick = (): void => {
        const differentFirstPage: boolean = firstPageCheckbox.checked;
        const differentOddEvenPages: boolean = oddEvenCheckbox.checked;
        Promise.all([
            fetchBytes(resourceBase + 'Northwind_logo.png'),
            fetchBytes(resourceBase + 'WinFAQ.txt')
        ]).then(([logo, textBytes]: Uint8Array[]) => {
            const text: string = new TextDecoder('utf-16le').decode(textBytes);
            const doc = WordDocument.create();
            const section = doc.lastSection;

            if (differentFirstPage) {
                section.pageSetup.differentFirstPage = true;
                insertFirstPageHeaderFooter(doc, section, logo);
                if (differentOddEvenPages) {
                    section.pageSetup.differentOddAndEvenPages = true;
                    insertOddPageHeaderFooter(doc, section, logo);
                    insertEvenPageHeaderFooter(doc, section, logo);
                } else {
                    insertOddPageHeaderFooter(doc, section, logo);
                }
            } else if (differentOddEvenPages) {
                section.pageSetup.differentOddAndEvenPages = true;
                insertOddPageHeaderFooter(doc, section, logo);
                insertEvenPageHeaderFooter(doc, section, logo);
            } else {
                insertOddPageHeaderFooter(doc, section, logo);
            }

            const paragraph = section.body.paragraphs[0];
            paragraph.paragraphFormat.afterSpacing = 0;
            paragraph.appendText(text);
            doc.save('HeaderAndFooter.docx');
        }).catch((err: Error) => {
            console.error('Generate DOCX failed:', err);
        });
    };
};
