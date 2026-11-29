import { loadCultureFiles } from '../common/culture-loader';
import { Button } from '@syncfusion/ej2-buttons';
import {
    WordDocument,
    PageOrientation,
    PageBordersApplyType,
    BorderStyle,
    Color
} from '@syncfusion/ej2-docx';

(window as any).default = (): void => {
    loadCultureFiles();
    let button: Button = new Button();
    button.appendTo('#wordDocumentSettingsBtn');
    button.element.onclick = (): void => {
        // A new document is created.
        const document = WordDocument.create();

        // Adding a section to the document.
        const section = document.sections[0];

        // Adding a paragraph to the section.
        let paragraph = section.body.paragraphs[0];

        // Document Properties

        // Setting document Properties
        document.builtinDocumentProperties.author = 'Essential DocIO';
        document.builtinDocumentProperties.applicationName = 'Essential DocIO';
        document.builtinDocumentProperties.category = 'Document Generator';
        document.builtinDocumentProperties.comments = 'This document was generated using Essential DocIO';
        document.builtinDocumentProperties.company = 'Syncfusion Inc';
        document.builtinDocumentProperties.subject = 'Native Word Generator';
        document.builtinDocumentProperties.keywords = 'Syncfusion';
        document.builtinDocumentProperties.manager = 'Sync Manager';
        document.builtinDocumentProperties.title = 'Essential DocIO';

        // Add a custom document Property
        document.customDocumentProperties.add('My_Doc_Date', new Date());
        document.customDocumentProperties.add('My_Doc', true);
        document.customDocumentProperties.add('My_ID', 1031);
        document.customDocumentProperties.add('My_Comment', 'Essential DocIO');

        // Remove a custom property
        document.customDocumentProperties.remove('My_Doc');

        // Content

        let text = paragraph.appendText('');
        text.characterFormat.fontName = 'Calibri';
        text.characterFormat.fontSize = 13;

        text = paragraph.appendText('This document is created with various Document Properties Summary Information and page settings information');
        text.characterFormat.fontName = 'Calibri';
        text.characterFormat.fontSize = 13;

        paragraph = section.body.appendParagraph();
        paragraph.breakCharacterFormat.fontName = 'Calibri';
        paragraph.breakCharacterFormat.fontSize = 13;

        paragraph = section.body.appendParagraph();
        text = paragraph.appendText('You can view Document Properties through: File -> Properties -> Summary/Custom.');

        text.characterFormat.fontName = 'Calibri';
        text.characterFormat.fontSize = 13;

        // Page Setup

        // Write section properties
        section.pageSetup.pageSize.width = 500;
        section.pageSetup.pageSize.height = 750;

        section.pageSetup.orientation = PageOrientation.Landscape;

        section.pageSetup.margins.bottom = 100;
        section.pageSetup.margins.top = 100;
        section.pageSetup.margins.left = 50;
        section.pageSetup.margins.right = 50;
        section.pageSetup.pageBordersApplyType = PageBordersApplyType.AllPages;
        section.pageSetup.borders.borderType = BorderStyle.DoubleWave;
        section.pageSetup.borders.color = Color.DarkBlue;

        paragraph = section.body.appendParagraph();

        paragraph.breakCharacterFormat.fontName = 'Calibri';
        paragraph.breakCharacterFormat.fontSize = 13;

        paragraph = section.body.appendParagraph();
        paragraph.breakCharacterFormat.fontName = 'Calibri';
        paragraph.breakCharacterFormat.fontSize = 13;

        paragraph = section.body.appendParagraph();
        text = paragraph.appendText('You can view Page setup options through File -> PageSetup.');

        text.characterFormat.fontName = 'Calibri';
        text.characterFormat.fontSize = 13;

        // Save
        document.save('DocumentSettings.docx');
    };
};
