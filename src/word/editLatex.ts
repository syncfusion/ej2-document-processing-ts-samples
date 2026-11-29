import { loadCultureFiles } from '../common/culture-loader';
import { Button } from '@syncfusion/ej2-buttons';
import { WordDocument, Math as WordMath } from '@syncfusion/ej2-docx';

async function generate(latex: string): Promise<void> {
    const res = await fetch('https://document.syncfusion.com/content/word-resources/EditEquationLaTeXInput.docx', { cache: 'no-cache' });
    if (!res.ok) {
        throw new Error('Failed to fetch input document: ' + res.status + ' ' + res.statusText);
    }
    const doc = WordDocument.load(new Uint8Array(await res.arrayBuffer()));
    const math = doc.body.paragraphs[2].items[0] as WordMath;
    if (math && latex) {
        math.mathParagraph.latex = latex;
    }
    doc.save('EditEquationLaTeX.docx');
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
    viewBtn.appendTo('#wordViewTemplateLatexBtn');
    viewBtn.element.onclick = (): void => {
        downloadTemplate('https://document.syncfusion.com/content/word-resources/EditEquationLaTeXInput.docx', 'EditEquationLaTeXInput.docx');
    };
    button.appendTo('#wordEditLatexBtn');
    button.element.onclick = (): void => {
        generate((document.getElementById('wordEditLatexLatex') as HTMLInputElement).value)
            .catch((err: Error) => { console.error('Generate DOCX failed:', err); });
    };
};
