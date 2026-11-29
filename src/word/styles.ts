import { loadCultureFiles } from '../common/culture-loader';
import { Button } from '@syncfusion/ej2-buttons';
import { Color, BorderStyle, ListType, ListPatternType, WordDocument } from '@syncfusion/ej2-docx';

(window as any).default = (): void => {
    loadCultureFiles();
    let button: Button = new Button();
    button.appendTo('#createbtn');
    button.element.onclick = (): void => {
        let doc = WordDocument.create();
        let builtInStyle = document.getElementById('Radio1') as HTMLInputElement;
        let section = doc.sections[0];
        if (builtInStyle && builtInStyle.checked) {
            // Heading1 to Heading6 built-in styles
            for (let i: number = 1; i <= 6; i++) {
                let para = section.paragraphs[section.paragraphs.count - 1];
                para.applyStyle('Heading' + i);
                para.appendText('Hello World. This para is written with style ' + para.styleId);
                para = section.body.appendParagraph();
            }

            // Applies the default bulleted list style.
            let browsers: string[] = ['Google Chrome', 'Mozilla Firefox', 'Internet Explorer', 'Microsoft Edge'];
            for (let i: number = 0; i < browsers.length; i++) {
                let listParagraph = section.body.appendParagraph();
                listParagraph.listFormat.applyDefBulletStyle();
                listParagraph.appendText(browsers[i]);
            }
        } else {
            // Custom paragraph style
            let style = doc.styles.addParagraphStyle('User_defined_style');
            style.paragraphFormat.backColor = Color.LightGray;
            style.paragraphFormat.afterSpacing = 18;
            style.paragraphFormat.beforeSpacing = 18;
            style.paragraphFormat.borders.borderType = BorderStyle.DotDash;
            style.paragraphFormat.borders.lineWidth = 0.5;
            style.paragraphFormat.lineSpacing = 15;
            style.characterFormat.fontName = 'Calibri';
            style.characterFormat.italic = true;
            
            let paragraph = section.paragraphs[0];
            paragraph.appendText('A new paragraph style is created and is applied to this paragraph.');
            paragraph.applyStyle('User_defined_style');

            // Custom list style
            let listStyle = doc.addListStyle(ListType.Numbered, 'User_defined_list');
            let level = listStyle.levels.getItem(0);
            level.patternType = ListPatternType.Arabic;
            level.startAt = 1;
            level.numberPrefix = '(';
            level.numberSuffix = ')';

            let listParagraph = section.body.appendParagraph();
            listParagraph.appendText('A custom list style is created and is applied to this paragraph.');
            listParagraph.listFormat.applyStyle('User_defined_list');
        }

        let bytes: Uint8Array = doc.saveSync();
        let copy: Uint8Array = new Uint8Array(bytes.byteLength);
        copy.set(bytes);
        let blob: Blob = new Blob([copy.buffer as ArrayBuffer], {
            type: 'application/vnd.openxmlformats-officedocument.wordprocessingml.document'
        });
        let url: string = URL.createObjectURL(blob);
        let anchor: HTMLAnchorElement = document.createElement('a');
        anchor.href = url;
        anchor.download = 'Styles.docx';
        document.body.appendChild(anchor);
        anchor.click();
        document.body.removeChild(anchor);
        URL.revokeObjectURL(url);
    };
};
