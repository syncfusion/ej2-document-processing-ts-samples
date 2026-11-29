import { loadCultureFiles } from '../common/culture-loader';
import { Button } from '@syncfusion/ej2-buttons';
import { WordDocument, Math as WordMath, Paragraph, TextRange } from '@syncfusion/ej2-docx';
import { OfficeMathBar, OfficeMathDelimiter, OfficeMathFraction, OfficeMathNArray, OfficeMathRadical, OfficeMathRunElement, OfficeMathScript } from '@syncfusion/ej2-office-common';

async function generate(): Promise<void> {
    const res = await fetch('https://document.syncfusion.com/content/word-resources/MathematicalEquation.docx', { cache: 'no-cache' });
    if (!res.ok) {
        throw new Error('Failed to fetch input document: ' + res.status + ' ' + res.statusText);
    }
    const doc = WordDocument.load(new Uint8Array(await res.arrayBuffer()));
    const body: any = doc.lastSection.body;

    let paragraph = body.items[3] as Paragraph;
    let math = paragraph.items[0] as WordMath;
    const mathRadical = math.mathParagraph.maths[0].functions[1] as OfficeMathRadical;
    const mathFraction = mathRadical.equation.functions[0] as OfficeMathFraction;
    const mathNAry = mathFraction.numerator.functions[0] as OfficeMathNArray;
    let mathScript = mathNAry.equation.functions[0] as OfficeMathScript;
    const mathDelimiter = mathScript.equation.functions[0] as OfficeMathDelimiter;
    mathScript = mathDelimiter.equations[0].functions[0] as OfficeMathScript;
    let mathParaItem = mathScript.equation.functions[0] as OfficeMathRunElement;
    (mathParaItem.item as TextRange).text = 'x';
    let mathBar = mathDelimiter.equations[0].functions[2] as OfficeMathBar;
    mathParaItem = mathBar.equation.functions[0] as OfficeMathRunElement;
    (mathParaItem.item as TextRange).text = 'x';

    paragraph = body.items[6] as Paragraph;
    math = paragraph.items[0] as WordMath;
    mathScript = math.mathParagraph.maths[0].functions[0] as OfficeMathScript;
    mathParaItem = mathScript.equation.functions[0] as OfficeMathRunElement;
    (mathParaItem.item as TextRange).text = 'x';

    paragraph = body.items[7] as Paragraph;
    const math2 = paragraph.items[0] as WordMath;
    mathBar = math2.mathParagraph.maths[0].functions[0] as OfficeMathBar;
    mathParaItem = mathBar.equation.functions[0] as OfficeMathRunElement;
    (mathParaItem.item as TextRange).text = 'x';

    doc.save('EditEquation.docx');
}

function downloadTemplate(url: string, fileName: string): void {
    fetch(url, { cache: 'no-cache' })
        .then((res: Response) => {
            if (!res.ok) { throw new Error('Failed to fetch ' + url + ': ' + res.status + ' ' + res.statusText); }
            return res.blob();
        })
        .then((blob: Blob) => {
            const objectUrl: string = URL.createObjectURL(blob);
            const a: HTMLAnchorElement = document.createElement('a');
            a.href = objectUrl;
            a.download = fileName;
            document.body.appendChild(a);
            a.click();
            document.body.removeChild(a);
            URL.revokeObjectURL(objectUrl);
        })
        .catch((err: Error) => { console.error('View Template failed:', err); });
}

(window as any).default = (): void => {
    loadCultureFiles();
    const button: Button = new Button();
    var viewBtn = new Button();
    viewBtn.appendTo('#wordViewTemplateEquationBtn');
    viewBtn.element.onclick = (): void => {
        downloadTemplate('https://document.syncfusion.com/content/word-resources/MathematicalEquation.docx', 'MathematicalEquation.docx');
    };
    button.appendTo('#wordEditEquationBtn');
    button.element.onclick = (): void => {
        generate()
            .catch((err: Error) => { console.error('Generate DOCX failed:', err); });
    };
};
