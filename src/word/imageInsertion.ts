import { loadCultureFiles } from '../common/culture-loader';
import { Button } from '@syncfusion/ej2-buttons';
import {HorizontalAlignment, HorizontalOrigin, TextWrappingStyle, VerticalAlignment, VerticalOrigin, WordDocument} from '@syncfusion/ej2-docx';

const imageUrl: string = 'https://document.syncfusion.com/content/word-resources/Image.png';

function fetchImageBytes(url: string): Promise<Uint8Array> {
    return fetch(url, { cache: 'no-cache' })
        .then((res: Response) => {
            if (!res.ok) {
                throw new Error('Failed to fetch ' + url + ': ' + res.status + ' ' + res.statusText);
            }
            return res.arrayBuffer();
        })
        .then((buf: ArrayBuffer) => new Uint8Array(buf));
}

(window as any).default = (): void => {
    loadCultureFiles();
    let button: Button = new Button();
    button.appendTo('#wordImageInsertionBtn');
    button.element.onclick = (): void => {
        fetchImageBytes(imageUrl).then((imageBytes: Uint8Array) => {
            let doc = WordDocument.create();
            let section = doc.sections[0];
            let paragraph = section.paragraphs[0];
            paragraph.appendText('This paragraph has picture. ');
            
            // Appends new picture
            let picture = paragraph.appendImage(imageBytes);

            // Sets text wrapping style. When the wrapping style is inline, the image is not absolutely positioned.
            picture.textWrappingStyle = TextWrappingStyle.Square;

            // Sets horizontal and vertical origin
            picture.horizontalOrigin = HorizontalOrigin.Page;
            picture.verticalOrigin = VerticalOrigin.Paragraph;

            picture.width = 150;
            picture.height = 100;

            // Sets horizontal and vertical position for the picture
            picture.horizontalPosition = 200;
            picture.verticalPosition = 150;

            // Sets lock aspect ratio for the picture
            picture.lockAspectRatio = true;
            picture.name = 'PictureName';

            // Sets horizontal and vertical alignments
            picture.horizontalAlignment = HorizontalAlignment.Center;
            picture.verticalAlignment = VerticalAlignment.Bottom;

            // Sets 45 degree rotation
            picture.rotation = 45;
            doc.save('ImageInsertion.docx');
        }).catch((err: Error) => {
            console.error('Generate DOCX failed:', err);
        });
    };
};
