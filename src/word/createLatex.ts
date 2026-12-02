import { loadCultureFiles } from '../common/culture-loader';
import { Button } from '@syncfusion/ej2-buttons';
import { WordDocument, ParagraphAlignment } from '@syncfusion/ej2-docx';

async function generate(latex: string): Promise<void> {
    const doc = WordDocument.create();
    const section = doc.sections[0];
    section.pageSetup.margins.top = 72;
    section.pageSetup.margins.bottom = 72;
    section.pageSetup.margins.left = 72;
    section.pageSetup.margins.right = 72;

    let paragraph = section.body.appendParagraph();
    const textRange = paragraph.appendText('Mathematical equation');
    textRange.characterFormat.fontSize = 28;
    paragraph.paragraphFormat.horizontalAlignment = ParagraphAlignment.Center;
    paragraph.paragraphFormat.afterSpacing = 12;

    paragraph = section.body.appendParagraph();
    if (latex) {
        paragraph.appendMath(latex);
    }
    doc.save('CreateEquationLaTeX.docx');
}

(window as any).default = (): void => {
    loadCultureFiles();
    const button: Button = new Button();
    button.appendTo('#wordCreateLatexBtn');
    button.element.onclick = (): void => {
        generate((document.getElementById('wordCreateLatexLatex') as HTMLInputElement).value)
            .catch((err: Error) => { console.error('Generate DOCX failed:', err); });
    };
};
