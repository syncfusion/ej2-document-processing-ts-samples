import { loadCultureFiles } from '../common/culture-loader';
import { Button } from '@syncfusion/ej2-buttons';
import { Presentation } from '@syncfusion/ej2-pptx';

const inputTemplateUrl =
    'https://document.syncfusion.com/content/powerpoint-resources/FindAndHighlightInput.pptx';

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

export async function findAndHighlight(): Promise<void> {
    const searchText = (document.getElementById('searchText') as HTMLInputElement).value;
    const matchCase = (document.getElementById('matchCase') as HTMLInputElement).checked;
    const matchWholeWord = (document.getElementById('matchWholeWord') as HTMLInputElement).checked;
    const highlightFirst = (document.getElementById('highlightFirst') as HTMLInputElement).checked;

    // Open existing presentation
    const response = await fetch(inputTemplateUrl);

    const pptxBytes = new Uint8Array(
        await response.arrayBuffer()
    );

    const presentation = await Presentation.open(pptxBytes);

    if (highlightFirst) {
        const textSelection = presentation.find(
            searchText,
            matchCase,
            matchWholeWord
        );

        if (textSelection) {
            const textPart = textSelection.getAsOneTextPart();
            textPart.font.highlightColor = '#FBF719';
        }
    } else {
        const textSelections = presentation.findAll(
            searchText,
            matchCase,
            matchWholeWord
        );

        for (const textSelection of textSelections) {
            const textPart = textSelection.getAsOneTextPart();
            textPart.font.highlightColor = '#FBF719';
        }
    }

    await presentation.save('FindAndHighlight.pptx');
}

(window as any).default = (): void => {
    loadCultureFiles();

    const viewButton: Button = new Button();
    viewButton.appendTo('#viewTemplate');
    viewButton.element.onclick = (): void => {
        downloadTemplate(inputTemplateUrl, 'FindAndHighlightInput.pptx');
    };

    const highlightButton: Button = new Button();
    highlightButton.appendTo('#findAndHighlight');
    highlightButton.element.onclick = (): void => {
        void findAndHighlight();
    };
};
