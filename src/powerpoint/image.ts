import { loadCultureFiles } from '../common/culture-loader';
import { Button } from '@syncfusion/ej2-buttons';
import { HorizontalAlignmentType, Presentation, SlideLayoutType } from '@syncfusion/ej2-pptx';

async function createAndDownloadImagePresentation() {
    const IMAGE_URL1 = 'https://document.syncfusion.com/content/powerpoint-resources/intro.png';
    const IMAGE_URL2 = 'https://document.syncfusion.com/content/powerpoint-resources/model.png';
    const imageBytes3 = await fetchBytes(IMAGE_URL1);
    const imageBytes4 = await fetchBytes(IMAGE_URL2);

    const doc = Presentation.create();

    // ---------- Slide 1: full-bleed image + two centered text boxes ----------
    const slide1 = doc.slides.add({ layout: SlideLayoutType.Blank });

    // Image fully fitted to the slide
    slide1.shapes.addPicture({
        data: imageBytes3,
        name: 'Cover Image',
        bounds: { x: 0, y: 0, width: 960, height: 540 }
    });

    const heading = slide1.shapes.addTextBox({
        name: 'Title',
        bounds: { x: 265, y: 191, width: 480, height: 36}
    });
    heading.addText('Adventure Works', { bold: true, fontSize: 40, color: '#ffffff' });
    const paragraphs = heading.textBody?.paragraphs ?? ([] as any);
    const paragraph = paragraphs[paragraphs.length - 1];
    if (paragraph !== undefined) {
        paragraph.horizontalAlignment = HorizontalAlignmentType.Bottom;
    }

    const subheading = slide1.shapes.addTextBox({
        name: 'Subtitle',
        bounds: { x: 265, y: 234, width: 480, height: 60 }
    });
    subheading.addText('A brief presentation', { fontSize: 10, color: '#ffffff'});
    const paragraphs1 = subheading.textBody?.paragraphs ?? ([] as any);
    const paragraph1 = paragraphs1[paragraphs1.length - 1];
    if (paragraph1 !== undefined) {
        paragraph1.horizontalAlignment = HorizontalAlignmentType.Left;
    }

    // ---------- Slide 2: centered image + heading box in top-left ----------
    const slide2 = doc.slides.add({ layout: SlideLayoutType.Blank });

    // Heading text box anchored to the top-left corner
    const heading3 = slide2.shapes.addTextBox({
        name: 'Heading',
        bounds: { x: 40, y: 24, width: 300, height: 50 }
    });
    heading3.addText('Our business model', { bold: true, fontSize: 30 });

    // Image centered on the slide
    const imgW = 700;
    const imgH = (306 / 1055) * imgW; // ≈ 203
    slide2.shapes.addPicture({
        data: imageBytes4,
        name: 'Center Image',
        bounds: {
            x: 130,
            y: 168.5,
            width: imgW,
            height: imgH
        }
    });

    // ---------- Save ----------
    await doc.save('Image.pptx');
}

async function fetchBytes(url: string): Promise<Uint8Array> {
    const response: Response = await fetch(url, { cache: 'no-cache' });
    if (!response.ok) {
        throw new Error(`Failed to load ${url}: ${response.status} ${response.statusText}`);
    }
    return new Uint8Array(await response.arrayBuffer());
}

// Initialize the button and attach click handler
(window as any).default = (): void => {
    loadCultureFiles();
    const button: Button = new Button();
    button.appendTo('#imageBtn');
    button.element.onclick = (): void => {
        createAndDownloadImagePresentation();
    };
};
