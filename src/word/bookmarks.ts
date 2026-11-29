import { loadCultureFiles } from '../common/culture-loader';
import { Button } from '@syncfusion/ej2-buttons';
import { WordDocument } from '@syncfusion/ej2-docx';

(window as any).default = (): void => {
    loadCultureFiles();
    let button: Button = new Button();
    button.appendTo('#wordBookmarksBtn');
    button.element.onclick = (): void => {
        let doc = WordDocument.create();

        // Get the last section.
        let section = doc.lastSection;

        // Get the first paragraph in the section.
        let paragraph = section.body.paragraphs[0];
        paragraph.appendText("This document demonstrates Essential DocIO's Bookmark functionality.").characterFormat.fontSize = 14;
        section.body.appendParagraph();

        paragraph = section.body.appendParagraph();
        paragraph.appendText("1. Inserting Bookmark Text").characterFormat.fontSize = 12;
        section.body.appendParagraph();
        paragraph = section.body.appendParagraph();

        // Bookmark
        paragraph.appendBookmarkStart("Bookmark");
        paragraph.appendText("Bookmark Text");
        paragraph.appendBookmarkEnd("Bookmark");
        section.body.appendParagraph();
        paragraph = section.body.appendParagraph();

        // Hidden bookmark
        paragraph.appendBookmarkStart("_HiddenText");
        let hiddenText = paragraph.appendText("2. Hidden Bookmark Text");
        hiddenText.characterFormat.fontName = "Comic Sans MS";
        hiddenText.characterFormat.fontSize = 10;
        paragraph.appendBookmarkEnd("_HiddenText");
        section.body.appendParagraph();
        paragraph = section.body.appendParagraph();
        paragraph.appendText("3. Nested Bookmarks").characterFormat.fontSize = 12;

        // Nested bookmarks
        section.body.appendParagraph();
        paragraph = section.body.appendParagraph();
        paragraph.appendBookmarkStart("Main");
        paragraph.appendText(" Main data ");
        paragraph.appendBookmarkStart("Nested");
        paragraph.appendText(" Nested data ");
        paragraph.appendBookmarkStart("NestedNested");
        paragraph.appendText(" Nested Nested ");
        paragraph.appendBookmarkEnd("NestedNested");
        paragraph.appendText(" data Nested ");
        paragraph.appendBookmarkEnd("Nested");
        paragraph.appendText(" Data Main ");
        paragraph.appendBookmarkEnd("Main");

        doc.save('Bookmarks.docx');
    };
};
