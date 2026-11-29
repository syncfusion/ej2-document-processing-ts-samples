import { loadCultureFiles } from '../common/culture-loader';
import { Button } from '@syncfusion/ej2-buttons';
import { WordDocument } from '@syncfusion/ej2-docx';

async function generate(): Promise<void> {
    const response = await fetch('https://document.syncfusion.com/content/word-resources/HTMLToWord.html', { cache: 'no-cache' });
    if (!response.ok) {
        throw new Error('Failed to fetch input HTML: ' + response.status + ' ' + response.statusText);
    }
    const bytes = new Uint8Array(await response.arrayBuffer());
    const document = WordDocument.openSync(bytes);
    document.save('HTMLToWord.docx');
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
    const viewBtn: Button = new Button();
    viewBtn.appendTo('#wordViewTemplateHtmlBtn');
    viewBtn.element.onclick = (): void => {
        downloadTemplate('https://document.syncfusion.com/content/word-resources/HTMLToWord.html', 'HTMLToWord.html');
    };
    button.appendTo('#wordHtmlToWordBtn');
    button.element.onclick = (): void => {
        generate()
            .catch((err: Error) => { console.error('Generate DOCX failed:', err); });
    };
};
