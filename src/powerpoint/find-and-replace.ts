import { loadCultureFiles } from '../common/culture-loader';
import { Button } from '@syncfusion/ej2-buttons';
import { Presentation } from '@syncfusion/ej2-pptx';

const inputTemplateUrl =
    'https://document.syncfusion.com/content/powerpoint-resources/FindAndReplaceInput.pptx';

function isFindUsingChanged(element: HTMLSelectElement): void {
    const selectedValue = element.value;

    const findTextContainer =
        document.getElementById('findTextContainer') as HTMLDivElement;

    const findRegexContainer =
        document.getElementById('findRegexContainer') as HTMLDivElement;

    const matchCase =
        document.getElementById('matchCase') as HTMLInputElement;

    const matchWholeWord =
        document.getElementById('matchWholeWord') as HTMLInputElement;

    const replaceFirst =
        document.getElementById('replaceFirst') as HTMLInputElement;

    if (selectedValue === '1') {
        findTextContainer.style.display = 'none';
        findRegexContainer.style.display = 'block';

        matchCase.checked = false;
        matchWholeWord.checked = false;
        replaceFirst.checked = false;

        matchCase.disabled = true;
        matchWholeWord.disabled = true;
    } else {
        findTextContainer.style.display = 'block';
        findRegexContainer.style.display = 'none';

        matchCase.checked = false;
        matchWholeWord.checked = false;
        replaceFirst.checked = false;

        matchCase.disabled = false;
        matchWholeWord.disabled = false;
    }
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

export async function findAndReplace(): Promise<void> {
    const response = await fetch(inputTemplateUrl);

    const pptxBytes = new Uint8Array(
        await response.arrayBuffer()
    );

    const presentation = await Presentation.open(pptxBytes);

    const findUsing =
        (document.getElementById('findUsing') as HTMLSelectElement).value;

    const replaceFirst =
        (document.getElementById('replaceFirst') as HTMLInputElement).checked;

    if (findUsing === '0') {
        const findText =
            (document.getElementById('findText') as HTMLInputElement).value;

        const replaceText =
            (document.getElementById('replaceText') as HTMLInputElement).value;

        const matchCase =
            (document.getElementById('matchCase') as HTMLInputElement).checked;

        const matchWholeWord =
            (document.getElementById('matchWholeWord') as HTMLInputElement)
                .checked;

        if (replaceFirst) {
            const textSelection = presentation.find(
                findText,
                matchCase,
                matchWholeWord
            );

            if (textSelection) {
                textSelection.getAsOneTextPart().text = replaceText;
            }
        } else {
            const textSelections = presentation.findAll(
                findText,
                matchCase,
                matchWholeWord
            );

            for (const textSelection of textSelections) {
                textSelection.getAsOneTextPart().text = replaceText;
            }
        }
    } else {
        const regexPattern =
            (document.getElementById('findRegex') as HTMLInputElement).value;

        const replaceText =
            (document.getElementById('replaceTextRegex') as HTMLInputElement)
                .value;

        const regex = new RegExp(regexPattern, 'g');

        const textSelections = presentation.findAll(regex);

        for (const textSelection of textSelections) {
            textSelection.getAsOneTextPart().text = replaceText;
        }
    }

    await presentation.save('FindAndReplace.pptx');
}

(window as any).default = (): void => {
    loadCultureFiles();

    const viewButton: Button = new Button();
    viewButton.appendTo('#viewTemplate');
    viewButton.element.onclick = (): void => {
        downloadTemplate(inputTemplateUrl, 'FindAndReplaceInput.pptx');
    };

    const replaceButton: Button = new Button();
    replaceButton.appendTo('#findAndReplace');
    replaceButton.element.onclick = (): void => {
        void findAndReplace();
    };

    const findUsingElement = document.getElementById('findUsing') as HTMLSelectElement;
    if (findUsingElement) {
        findUsingElement.onchange = (e) => {
            isFindUsingChanged(e.target as HTMLSelectElement);
        };
    }
};
