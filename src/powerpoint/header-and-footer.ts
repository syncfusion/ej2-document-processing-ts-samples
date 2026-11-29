import { loadCultureFiles } from '../common/culture-loader';
import { Button } from '@syncfusion/ej2-buttons';
import { Presentation } from '@syncfusion/ej2-pptx';

const inputTemplateUrl =
    'https://document.syncfusion.com/content/powerpoint-resources/HeaderFooterTemplate.pptx';

export async function addHeadersAndFooters(): Promise<void> {

    // Open an existing presentation.
    const response = await fetch(inputTemplateUrl);
    const pptxBytes = new Uint8Array(await response.arrayBuffer());

    const presentation = await Presentation.open(pptxBytes);

    // Add date-time, footer, and slide number to all slides.
    for (const slide of presentation.slides) {

        slide.headersFooters.dateAndTime.visible = true;

        slide.headersFooters.footer.visible = true;
        slide.headersFooters.footer.text = 'Footer';

        slide.headersFooters.slideNumber.visible = true;
    }

    // Add a notes slide to the first slide.
    const notesSlide = presentation.slides[0].addNotesSlide();

    // Add a header to the notes slide.
    notesSlide.headersFooters.header.visible = true;
    notesSlide.headersFooters.header.text = 'Header';

    // Save the presentation.
    await presentation.save('HeaderFooter.pptx');
}

// Initialize the button and attach click handler
(window as any).default = (): void => {
    loadCultureFiles();
    const button: Button = new Button();
    button.appendTo('#createBtn');
    button.element.onclick = (): void => {
        addHeadersAndFooters().catch((e) => console.error(e));
    };
};
