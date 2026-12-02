import { loadCultureFiles } from '../common/culture-loader';
import { Pdf3DActivationMode, Pdf3DAnnotation, Pdf3DAnnotationType, Pdf3DDeactivationMode, PdfAnnotationBorder, PdfAnnotationFlag, PdfAnnotationState, PdfAnnotationStateModel, PdfBitmap, PdfBorderEffect, PdfBorderEffectStyle, PdfBrush, PdfCircleAnnotation, PdfDocument, PdfEllipseAnnotation, PdfFontFamily, PdfFreeTextAnnotation, PdfInkAnnotation, PdfLineAnnotation, PdfMeasurementUnit, PdfPage, PdfPen, PdfPolygonAnnotation, PdfPopupAnnotation, PdfRectangleAnnotation, PdfRedactionAnnotation, PdfRichMediaActivationMode, PdfRichMediaAnnotation, PdfRichMediaContentType, PdfRichMediaDeactivationMode, PdfRichMediaPresentationStyle, PdfRotationAngle, PdfRubberStampAnnotation, PdfSoundAnnotation, PdfSoundChannels, PdfSoundEncoding, PdfSoundIcon, PdfSquareAnnotation, PdfStandardFont, PdfTextAlignment, PdfTextMarkupAnnotation, PdfTextMarkupAnnotationType } from '@syncfusion/ej2-pdf';

const u3dFileUrl: string = 'https://document.syncfusion.com/content/pdf-resources/threeLevelHierarchy.u3d';
const videoFileUrl: string = 'https://document.syncfusion.com/content/pdf-resources/Video.mp4';
const soundFileUrl: string = 'https://document.syncfusion.com/content/pdf-resources/Sound.mp3';
const videoImageUrl: string = 'https://document.syncfusion.com/content/pdf-resources/richmedia.jpg';
const soundImageUrl: string = 'https://document.syncfusion.com/content/pdf-resources/richmedia_sound.jpg';

(window as any).default = (): void => {
    loadCultureFiles();
    // Wire up the create button.
    const submitElement: HTMLInputElement | null = document.getElementById('submit') as HTMLInputElement | null;
    if (submitElement) {
        submitElement.addEventListener('click', (event: Event): void => {
            event.preventDefault();
            void createAndSavePdf();
        });
    }
    // Wire up the flatten button; disabled until a file is chosen.
    const flattenButton: HTMLInputElement | null = document.getElementById('flatternButton') as HTMLInputElement | null;
    if (flattenButton) {
        flattenButton.setAttribute('aria-disabled', 'true');
        flattenButton.addEventListener('click', (event: Event): void => {
            event.preventDefault();
            void flattenUploadedPdf();
        });
    }
    // Enable the flatten button when a file is selected and show its name.
    const fileUpload: HTMLInputElement | null = document.getElementById('file') as HTMLInputElement | null;
    if (fileUpload) {
        fileUpload.addEventListener('change', (): void => {
            const button: HTMLInputElement | null = document.getElementById('flatternButton') as HTMLInputElement | null;
            const fileNameDisplay: HTMLSpanElement | null = document.getElementById('fileNameDisplay') as HTMLSpanElement | null;
            const enabled: boolean = !!(fileUpload.files && fileUpload.files.length > 0);
            if (button) {
                button.disabled = !enabled;
                button.setAttribute('aria-disabled', (!enabled).toString());
            }
            if (fileNameDisplay) {
                fileNameDisplay.textContent = enabled && fileUpload.files ? fileUpload.files[0].name : 'No file chosen';
            }
        });
    }
    // Creates the note host element used to display validation messages.
    function ensureNoteHost(): HTMLDivElement {
        let host: HTMLDivElement | null = document.getElementById('noteMessage') as HTMLDivElement | null;
        if (!host) {
            host = document.createElement('div');
            host.id = 'noteMessage';
            host.style.display = 'none';
            host.style.color = '#b00020';
            host.style.fontWeight = '600';
            host.style.margin = '8px 0';
            host.setAttribute('role', 'alert');
            host.setAttribute('aria-live', 'assertive');
            const controlSection: HTMLElement = document.querySelector('.control-section') as HTMLElement || document.body;
            controlSection.insertBefore(host, controlSection.firstChild);
        }
        return host;
    }
    // Shows a note message to the user.
    function showNote(message: string): void {
        const noteElement: HTMLDivElement = ensureNoteHost();
        noteElement.textContent = message;
        noteElement.style.display = 'block';
    }
    // Hides the note message.
    function hideNote(): void {
        const noteElement: HTMLDivElement | null = document.getElementById('noteMessage') as HTMLDivElement | null;
        if (noteElement) {
            noteElement.style.display = 'none';
        }
    }
    // Reads the flatten checkbox state, supporting both plain and ej2 checkboxes.
    function getFlattenCheckboxChecked(): boolean {
        const element: any = document.getElementById('checkboxFlatten');
        if (!element) {
            return false;
        }
        if ('checked' in element) {
            return !!element.checked;
        }
        if (element.ej2_instances && element.ej2_instances[0] && 'checked' in element.ej2_instances[0]) {
            return !!element.ej2_instances[0].checked;
        }
        return false;
    }
    // Loads the media inputs and builds the annotations document.
    async function createAndSavePdf(): Promise<void> {
        hideNote();
        try {
            // Load all media resources required by the annotations.
            const modelData: Uint8Array = await readInputData(u3dFileUrl, 'threeLevelHierarchy.u3d');
            const videoData: Uint8Array = await readInputData(videoFileUrl, 'Video.mp4');
            const soundBytes: Uint8Array = await readInputData(soundFileUrl, 'Sound.mp3');
            const videoImageData: Uint8Array = await readInputData(videoImageUrl, 'richmedia.jpg');
            const soundImageData: Uint8Array = await readInputData(soundImageUrl, 'richmedia_sound.jpg');
            const soundData: { data: Uint8Array, rate: number, channels: PdfSoundChannels, bits: number, encoding: PdfSoundEncoding, fileName: string } = await createSoundAnnotationData(soundBytes);
            const videoImage: PdfBitmap = new PdfBitmap(videoImageData);
            const soundImage: PdfBitmap = new PdfBitmap(soundImageData);
            const pdfDocument: PdfDocument = new PdfDocument();
            const font: PdfStandardFont = new PdfStandardFont(PdfFontFamily.helvetica, 10);
            const blackBrush: PdfBrush = new PdfBrush({ r: 0, g: 0, b: 0 });
            createExistingAnnotationPages(pdfDocument, font, blackBrush);
            createAdvancedAnnotationPage(pdfDocument, font, blackBrush, modelData, videoData, soundBytes, soundData, videoImage, soundImage);
            if (getFlattenCheckboxChecked()) {
                // Flatten via a reload so all created annotations are flattened.
                const data: Uint8Array = pdfDocument.save();
                pdfDocument.destroy();
                const loadedDocument: PdfDocument = new PdfDocument(data);
                loadedDocument.flatten = true;
                loadedDocument.save('AnnotationFlatten.pdf');
                loadedDocument.destroy();
            } else {
                pdfDocument.save('Annotation.pdf');
                pdfDocument.destroy();
            }
        } catch (error: any) {
            showNote(error?.message || 'Error while creating annotations PDF.');
        }
    }
    // Creates the first page with basic annotation types.
    function createExistingAnnotationPages(pdfDocument: PdfDocument, font: PdfStandardFont, brush: PdfBrush): void {
        const page: PdfPage = pdfDocument.addPage();
        page.graphics.drawString('Annotation with Comments and Reviews', font, { x: 30, y: 10, width: 250, height: 30 }, brush);
        const text: string =
            'Adventure Works Cycles, the fictitious company on which the AdventureWorks ' +
            'sample databases are based, is a large, multinational manufacturing company. ' +
            'The company manufactures and sells metal and composite bicycles to North American, ' +
            'European and Asian commercial markets. While its base operation is located in ' +
            'Washington with 290 employees, several regional sales teams are located throughout ' +
            'their market base.';
        page.graphics.drawString(text, font, { x: 30, y: 40, width: page.graphics.clientSize.width - 60, height: 60 }, brush);
        // Highlight annotation over the paragraph text.
        const textMarkupAnnotation: PdfTextMarkupAnnotation = new PdfTextMarkupAnnotation('Highlight', { x: 147, y: 63.5, width: 258, height: 10 }, {
            author: 'Annotation',
            opacity: 1,
            subject: 'Comments and Reviews',
            textMarkupType: PdfTextMarkupAnnotationType.highlight,
            textMarkUpColor: { r: 255, g: 255, b: 0 },
            innerColor: { r: 255, g: 0, b: 0 }
        });
        textMarkupAnnotation.modifiedDate = new Date(2015, 1, 18);
        textMarkupAnnotation.color = { r: 255, g: 255, b: 0 };
        textMarkupAnnotation.flags = PdfAnnotationFlag.print;
        // Comment and reply chain on the highlight annotation.
        const userQuery: PdfPopupAnnotation = new PdfPopupAnnotation({ author: 'John' });
        userQuery.text = 'Can you please change South Asian to Asian?';
        userQuery.modifiedDate = new Date(2015, 1, 18);
        textMarkupAnnotation.comments.add(userQuery);
        const userAnswer: PdfPopupAnnotation = new PdfPopupAnnotation({ author: 'Smith' });
        userAnswer.text = 'South Asian has changed as Asian';
        userAnswer.modifiedDate = new Date(2015, 1, 18);
        textMarkupAnnotation.comments.add(userAnswer);
        // Review states on the reply annotation.
        const completedReview: PdfPopupAnnotation = new PdfPopupAnnotation({
            author: 'Smith',
            state: PdfAnnotationState.completed,
            stateModel: PdfAnnotationStateModel.review
        });
        completedReview.modifiedDate = new Date(2015, 1, 18);
        userAnswer.reviewHistory.add(completedReview);
        const acceptedReview: PdfPopupAnnotation = new PdfPopupAnnotation({
            author: 'John',
            state: PdfAnnotationState.accepted,
            stateModel: PdfAnnotationStateModel.review
        });
        acceptedReview.modifiedDate = new Date(2015, 1, 18);
        userAnswer.reviewHistory.add(acceptedReview);
        page.annotations.add(textMarkupAnnotation);
        // Circle annotation.
        const circleAnnotation: PdfCircleAnnotation = new PdfCircleAnnotation({ x: 350, y: 170, width: 80, height: 80 }, {
            innerColor: { r: 255, g: 255, b: 0 },
            color: { r: 255, g: 0, b: 0 },
            author: 'Syncfusion',
            subject: 'CircleAnnotation'
        });
        circleAnnotation.modifiedDate = new Date(2015, 1, 18);
        circleAnnotation.flags = PdfAnnotationFlag.print;
        page.annotations.add(circleAnnotation);
        page.graphics.drawString('Circle Annotation', font, { x: 350, y: 130, width: 250, height: 30 }, brush);
        // Ellipse annotation.
        const ellipseAnnotation: PdfEllipseAnnotation = new PdfEllipseAnnotation({ x: 30, y: 150, width: 50, height: 100 }, {
            text: 'Ellipse Annotation',
            color: { r: 255, g: 0, b: 0 },
            innerColor: { r: 255, g: 255, b: 0 }
        });
        ellipseAnnotation.flags = PdfAnnotationFlag.print;
        page.annotations.add(ellipseAnnotation);
        page.graphics.drawString('Ellipse Annotation', font, { x: 30, y: 130, width: 250, height: 30 }, brush);
        // Square annotation.
        const squareAnnotation: PdfSquareAnnotation = new PdfSquareAnnotation({ x: 30, y: 300, width: 80, height: 80 }, {
            text: 'Square Annotation',
            innerColor: { r: 255, g: 0, b: 0 },
            color: { r: 255, g: 255, b: 0 }
        });
        squareAnnotation.flags = PdfAnnotationFlag.print;
        page.annotations.add(squareAnnotation);
        page.graphics.drawString('Square Annotation', font, { x: 30, y: 280, width: 250, height: 30 }, brush);
        // Rectangle annotation.
        const rectangleAnnotation: PdfRectangleAnnotation = new PdfRectangleAnnotation({ x: 350, y: 320, width: 100, height: 50 }, {
            text: 'Rectangle Annotation',
            innerColor: { r: 255, g: 0, b: 0 },
            color: { r: 255, g: 255, b: 0 }
        });
        rectangleAnnotation.flags = PdfAnnotationFlag.print;
        page.annotations.add(rectangleAnnotation);
        page.graphics.drawString('Rectangle Annotation', font, { x: 350, y: 280, width: 150, height: 30 }, brush);
        // Line annotation.
        const lineAnnotation: PdfLineAnnotation = new PdfLineAnnotation({ x: 400, y: 350 }, { x: 550, y: 350 }, {
            text: 'Line Annotation is one of the annotation types.',
            author: 'Syncfusion',
            subject: 'LineAnnotation'
        });
        lineAnnotation.modifiedDate = new Date(2015, 1, 18);
        lineAnnotation.text = 'PdfLineAnnotation';
        lineAnnotation.color = { r: 255, g: 0, b: 0 };
        lineAnnotation.setAppearance(true);
        lineAnnotation.flags = PdfAnnotationFlag.print;
        page.annotations.add(lineAnnotation);
        page.graphics.drawString('Line Annotation', font, { x: 400, y: 420, width: 150, height: 30 }, brush);
        // Polygon annotation with custom bounds.
        const polygonAnnotation: PdfPolygonAnnotation = new PdfPolygonAnnotation([
            { x: 50, y: 298 }, { x: 100, y: 325 }, { x: 200, y: 355 }, { x: 300, y: 230 }, { x: 180, y: 230 }
        ], {
            text: 'Polygon Annotation',
            color: { r: 255, g: 0, b: 0 },
            innerColor: { r: 255, g: 182, b: 193 }
        });
        polygonAnnotation.bounds = { x: 30, y: 210, width: 300, height: 200 };
        polygonAnnotation.setAppearance(true);
        polygonAnnotation.flags = PdfAnnotationFlag.print;
        page.annotations.add(polygonAnnotation);
        page.graphics.drawString('Polygon Annotation', font, { x: 50, y: 420, width: 150, height: 30 }, brush);
        // Free text annotation with callout lines.
        const freeText: PdfFreeTextAnnotation = new PdfFreeTextAnnotation({ x: 405, y: 645, width: 80, height: 30 }, {
            textMarkUpColor: { r: 0, g: 128, b: 0 },
            font: new PdfStandardFont(PdfFontFamily.helvetica, 7),
            text: 'Free Text with Callouts',
            borderColor: { r: 0, g: 0, b: 255 },
            border: new PdfAnnotationBorder({ width: 0.5 }),
            calloutLines: [{ x: 365, y: 700 }, { x: 379, y: 655 }, { x: 405, y: 655 }]
        });
        freeText.color = { r: 255, g: 255, b: 0 };
        freeText.border = new PdfAnnotationBorder({ width: 0.5 });
        freeText.flags = PdfAnnotationFlag.print;
        freeText.setAppearance(true);
        page.annotations.add(freeText);
        page.graphics.drawString('FreeText Annotation', font, { x: 400, y: 610, width: 150, height: 30 }, brush);
        // Ink annotation drawn from a fixed stroke point list.
        const inkAnnotation: PdfInkAnnotation = new PdfInkAnnotation({ x: 30, y: 580, width: 300, height: 400 }, createInkPoints() as any);
        inkAnnotation.color = { r: 255, g: 0, b: 0 };
        inkAnnotation.flags = PdfAnnotationFlag.print;
        page.annotations.add(inkAnnotation);
        page.graphics.drawString('Ink Annotation', font, { x: 30, y: 610, width: 150, height: 30 }, brush);
        createExistingSecondPage(pdfDocument, font, brush);
    }
    // Creates the second page with markup, cloud, stamp and redaction annotations.
    function createExistingSecondPage(pdfDocument: PdfDocument, font: PdfStandardFont, brush: PdfBrush): void {
        const secondPage: PdfPage = pdfDocument.addPage();
        const markupText: string = 'This is TextMarkup annotation!!!';
        secondPage.graphics.drawString(markupText, font, { x: 30, y: 70, width: 250, height: 30 }, brush);
        // Strikeout text markup annotation.
        const textMarkupAnnotation: PdfTextMarkupAnnotation = new PdfTextMarkupAnnotation('Strikeout', { x: 30, y: 70, width: 140, height: 11 }, {
            author: 'Annotation',
            opacity: 1,
            subject: 'pdftextmarkupannotation',
            textMarkUpColor: { r: 255, g: 255, b: 0 },
            textMarkupType: PdfTextMarkupAnnotationType.strikeOut,
            innerColor: { r: 255, g: 0, b: 0 }
        });
        textMarkupAnnotation.modifiedDate = new Date(2015, 1, 18);
        textMarkupAnnotation.color = { r: 255, g: 255, b: 0 };
        textMarkupAnnotation.flags = PdfAnnotationFlag.print;
        secondPage.annotations.add(textMarkupAnnotation);
        secondPage.graphics.drawString('TextMarkup Annotation', font, { x: 30, y: 40, width: 250, height: 30 }, brush);
        // Popup annotation with a rounded border.
        const popupAnnotation: PdfPopupAnnotation = new PdfPopupAnnotation({ color: { r: 0, g: 128, b: 0 }, open: true });
        popupAnnotation.border.width = 4;
        popupAnnotation.border.hRadius = 20;
        popupAnnotation.border.vRadius = 30;
        popupAnnotation.opacity = 1;
        popupAnnotation.text = 'Popup Annotation';
        popupAnnotation.bounds = { x: 430, y: 70, width: 30, height: 30 };
        popupAnnotation.setAppearance(true);
        popupAnnotation.flags = PdfAnnotationFlag.print;
        secondPage.annotations.add(popupAnnotation);
        secondPage.graphics.drawString('Popup Annotation', font, { x: 400, y: 40, width: 150, height: 30 }, brush);
        // Line measurement annotation with inch units.
        const lineMeasurement: PdfLineAnnotation = new PdfLineAnnotation({ x: 400, y: 630 }, { x: 550, y: 630 }, {
            author: 'Syncfusion',
            subject: 'LineAnnotation',
            measurementUnit: PdfMeasurementUnit.inch,
            color: { r: 255, g: 0, b: 0 },
            border: new PdfAnnotationBorder({ width: 2 })
        });
        lineMeasurement.modifiedDate = new Date(2015, 1, 18);
        lineMeasurement.measure = true;
        lineMeasurement.setAppearance(true);
        lineMeasurement.flags = PdfAnnotationFlag.print;
        secondPage.annotations.add(lineMeasurement);
        secondPage.graphics.drawString('Line Measurement Annotation', font, { x: 350, y: 130, width: 220, height: 30 }, brush);
        // Free text annotation rotated by 90 degrees.
        const rotatedFreeText: PdfFreeTextAnnotation = new PdfFreeTextAnnotation({ x: 80, y: 160, width: 100, height: 50 }, {
            textMarkUpColor: { r: 0, g: 128, b: 0 },
            font: new PdfStandardFont(PdfFontFamily.helvetica, 7),
            text: 'Free Text with Callouts',
            borderColor: { r: 0, g: 0, b: 255 },
            border: new PdfAnnotationBorder({ width: 0.5 }),
            calloutLines: [{ x: 45, y: 225 }, { x: 60, y: 180 }, { x: 80, y: 180 }]
        });
        rotatedFreeText.flags = PdfAnnotationFlag.print;
        rotatedFreeText.rotationAngle = PdfRotationAngle.angle90;
        rotatedFreeText.color = { r: 255, g: 255, b: 0 };
        rotatedFreeText.setAppearance(true);
        secondPage.annotations.add(rotatedFreeText);
        secondPage.graphics.drawString('Rotated FreeText Annotation', font, { x: 40, y: 130, width: 180, height: 30 }, brush);
        // Rectangle annotation with a cloudy border effect.
        const rectangleCloud: PdfRectangleAnnotation = new PdfRectangleAnnotation({ x: 40, y: 430, width: 100, height: 50 }, {
            text: 'Rectangle Cloud Annotation',
            color: { r: 255, g: 0, b: 0 },
            innerColor: { r: 0, g: 0, b: 255 },
            border: new PdfAnnotationBorder({ width: 1 })
        });
        const rectangleCloudEffect: PdfBorderEffect = new PdfBorderEffect();
        rectangleCloudEffect.intensity = 2;
        rectangleCloudEffect.style = PdfBorderEffectStyle.cloudy;
        rectangleCloud.borderEffect = rectangleCloudEffect;
        rectangleCloud.border.width = 1;
        rectangleCloud.setAppearance(true);
        rectangleCloud.flags = PdfAnnotationFlag.print;
        secondPage.annotations.add(rectangleCloud);
        secondPage.graphics.drawString('Rectangle Cloud Annotation', font, { x: 40, y: 390, width: 220, height: 30 }, brush);
        // Circle annotation with a cloudy border effect and opacity.
        const circleCloud: PdfCircleAnnotation = new PdfCircleAnnotation({ x: 50, y: 620, width: 120, height: 120 }, {
            text: 'Diameter',
            author: 'Syncfusion',
            color: { r: 255, g: 0, b: 0 },
            innerColor: { r: 0, g: 0, b: 255 },
            opacity: 0.9,
            border: new PdfAnnotationBorder({ width: 2, hRadius: 0, vRadius: 0 })
        });
        circleCloud.borderEffect.style = PdfBorderEffectStyle.cloudy;
        circleCloud.borderEffect.intensity = 1;
        circleCloud.flags = PdfAnnotationFlag.print;
        secondPage.annotations.add(circleCloud);
        secondPage.graphics.drawString('Circle Cloud Annotation', font, { x: 50, y: 580, width: 200, height: 30 }, brush);
        // Rubber stamp annotation.
        const rubberStamp: PdfRubberStampAnnotation = new PdfRubberStampAnnotation({ x: 355, y: 310, width: 150, height: 50 }, {
            text: 'Rubber Stamp Annotation',
            author: 'Syncfusion',
            color: { r: 255, g: 0, b: 0 }
        });
        rubberStamp.modifiedDate = new Date(2015, 1, 18);
        rubberStamp.flags = PdfAnnotationFlag.print;
        secondPage.annotations.add(rubberStamp);
        secondPage.graphics.drawString('Rubber Stamp Annotation', font, { x: 350, y: 260, width: 200, height: 30 }, brush);
        // Polygon annotation with a cloudy border effect.
        const polygonCloud: PdfPolygonAnnotation = new PdfPolygonAnnotation([
            { x: 436, y: 254 }, { x: 491, y: 324 }, { x: 461, y: 374 }, { x: 411, y: 344 },
            { x: 391, y: 294 }, { x: 431, y: 264 }, { x: 436, y: 254 }
        ], {
            text: 'Polygon Cloud Annotation',
            color: { r: 255, g: 0, b: 0 },
            innerColor: { r: 0, g: 0, b: 255 },
            border: new PdfAnnotationBorder({ width: 1 })
        });
        const polygonCloudEffect: PdfBorderEffect = new PdfBorderEffect();
        polygonCloudEffect.intensity = 2;
        polygonCloudEffect.style = PdfBorderEffectStyle.cloudy;
        polygonCloud.borderEffect = polygonCloudEffect;
        polygonCloud.setAppearance(true);
        polygonCloud.flags = PdfAnnotationFlag.print;
        secondPage.annotations.add(polygonCloud);
        secondPage.graphics.drawString('Polygon Cloud Annotation', font, { x: 350, y: 390, width: 200, height: 30 }, brush);
        // Free text annotation with a cloudy border.
        const freeTextCloud: PdfFreeTextAnnotation = new PdfFreeTextAnnotation({ x: 320, y: 630, width: 180, height: 80 }, {
            font: new PdfStandardFont(PdfFontFamily.helvetica, 10),
            textMarkUpColor: { r: 40, g: 40, b: 40 },
            borderColor: { r: 255, g: 0, b: 0 },
            opacity: 1,
            border: new PdfAnnotationBorder({ width: 1 })
        });
        freeTextCloud.color = { r: 0, g: 0, b: 255 };
        freeTextCloud.flags = PdfAnnotationFlag.print;
        freeTextCloud.borderEffect.style = PdfBorderEffectStyle.cloudy;
        freeTextCloud.borderEffect.intensity = 1;
        freeTextCloud.setAppearance(true);
        secondPage.annotations.add(freeTextCloud);
        secondPage.graphics.drawString('Free Text Cloud Annotation', font, { x: 340, y: 580, width: 200, height: 30 }, brush);
        // Redaction annotation with repeated overlay text.
        const redactionAnnotation: PdfRedactionAnnotation = new PdfRedactionAnnotation({ x: 30, y: 300, width: 100, height: 50 }, {
            borderColor: { r: 255, g: 0, b: 0 },
            innerColor: { r: 255, g: 165, b: 0 },
            textColor: { r: 0, g: 128, b: 0 },
            text: 'Redaction Annotation',
            font: new PdfStandardFont(PdfFontFamily.helvetica, 13),
            overlayText: 'REDACTED',
            repeatText: true,
            textAlignment: PdfTextAlignment.left
        });
        redactionAnnotation.setAppearance(true);
        redactionAnnotation.flags = PdfAnnotationFlag.print;
        secondPage.annotations.add(redactionAnnotation);
        secondPage.graphics.drawString('Redaction Annotation', font, { x: 40, y: 260, width: 150, height: 30 }, brush);
    }
    // Creates the third page with 3D, sound and rich media annotations.
    function createAdvancedAnnotationPage(pdfDocument: PdfDocument, font: PdfStandardFont, brush: PdfBrush, modelData: Uint8Array, videoData: Uint8Array, soundBytes: Uint8Array, soundData: { data: Uint8Array, rate: number, channels: PdfSoundChannels, bits: number, encoding: PdfSoundEncoding, fileName: string }, videoImage: PdfBitmap, soundImage: PdfBitmap): void {
        const page: PdfPage = pdfDocument.addPage();
        const borderPen: PdfPen = new PdfPen({ r: 150, g: 150, b: 150 }, 1);
        const whiteBrush: PdfBrush = new PdfBrush({ r: 255, g: 255, b: 255 });
        const lightBrush: PdfBrush = new PdfBrush({ r: 245, g: 245, b: 245 });
        const annotationWidth: number = 200;
        const annotationHeight: number = 125;
        // 3D annotation with explicit activation.
        page.graphics.drawString('3D Annotation', font, { x: 30, y: 50, width: 200, height: 20 }, brush);
        page.graphics.drawRectangle({ x: 30, y: 75, width: annotationWidth, height: annotationHeight }, borderPen, lightBrush);
        page.graphics.drawString('Click to activate 3D content', font, { x: 65, y: 125, width: 165, height: 20 }, brush);
        const threeDAnnotation: Pdf3DAnnotation = new Pdf3DAnnotation({ x: 30, y: 75, width: annotationWidth, height: annotationHeight }, {
            data: modelData,
            type: Pdf3DAnnotationType.U3D,
            activation: {
                mode: Pdf3DActivationMode.ExplicitActivation,
                deactivationMode: Pdf3DDeactivationMode.ExplicitDeactivation,
                showToolbar: true,
                showNavigationPane: true
            }
        });
        threeDAnnotation.flags = PdfAnnotationFlag.print;
        page.annotations.add(threeDAnnotation);
        // Sound annotation with decoded PCM audio.
        page.graphics.drawString('Sound Annotation', font, { x: 300, y: 50, width: 200, height: 20 }, brush);
        page.graphics.drawRectangle({ x: 300, y: 75, width: annotationWidth, height: annotationHeight }, borderPen, lightBrush);
        const soundAnnotation: PdfSoundAnnotation = new PdfSoundAnnotation({ x: 385, y: 95, width: 50, height: 50 }, {
            data: soundData.data,
            rate: soundData.rate,
            channels: soundData.channels,
            bits: soundData.bits,
            encoding: soundData.encoding,
            fileName: soundData.fileName,
            icon: PdfSoundIcon.Speaker
        });
        soundAnnotation.flags = PdfAnnotationFlag.print;
        page.annotations.add(soundAnnotation);
        page.graphics.drawString('Click the speaker icon to play audio', font, { x: 320, y: 160, width: 190, height: 20 }, brush);
        // Rich media annotation embedding the video; the appearance is drawn after adding to the page.
        page.graphics.drawString('Rich Media Annotation (Video)', font, { x: 30, y: 230, width: 220, height: 20 }, brush);
        drawPagePoster(page, videoImage, borderPen, whiteBrush, 30, 255, annotationWidth, annotationHeight);
        const videoRichMedia: PdfRichMediaAnnotation = new PdfRichMediaAnnotation({ x: 30, y: 255, width: annotationWidth, height: annotationHeight }, videoData, {
            fileName: 'Video.mp4',
            mimeType: 'video/mp4',
            contentType: PdfRichMediaContentType.Video,
            activationMode: PdfRichMediaActivationMode.ExplicitActivation,
            deactivationMode: PdfRichMediaDeactivationMode.ExplicitDeactivation,
            presentationStyle: PdfRichMediaPresentationStyle.Embedded
        });
        videoRichMedia.flags = PdfAnnotationFlag.print;
        page.annotations.add(videoRichMedia);
        drawMediaAppearance(videoRichMedia.appearance.normal.graphics, videoImage, borderPen, annotationWidth, annotationHeight);
        // Rich media annotation embedding the sound.
        page.graphics.drawString('Rich Media Annotation (Sound)', font, { x: 300, y: 230, width: 220, height: 20 }, brush);
        drawPagePoster(page, soundImage, borderPen, whiteBrush, 300, 255, annotationWidth, annotationHeight);
        const soundRichMedia: PdfRichMediaAnnotation = new PdfRichMediaAnnotation({ x: 300, y: 255, width: annotationWidth, height: annotationHeight }, soundBytes, {
            fileName: 'Sound.mp3',
            mimeType: 'audio/mpeg',
            contentType: PdfRichMediaContentType.Audio,
            activationMode: PdfRichMediaActivationMode.ExplicitActivation,
            deactivationMode: PdfRichMediaDeactivationMode.ExplicitDeactivation,
            presentationStyle: PdfRichMediaPresentationStyle.Embedded
        });
        soundRichMedia.flags = PdfAnnotationFlag.print;
        page.annotations.add(soundRichMedia);
        drawMediaAppearance(soundRichMedia.appearance.normal.graphics, soundImage, borderPen, annotationWidth, annotationHeight);
    }
    // Draws a placeholder rectangle with the media poster image on the page.
    function drawPagePoster(page: PdfPage, image: PdfBitmap, borderPen: PdfPen, backgroundBrush: PdfBrush, x: number, y: number, width: number, height: number): void {
        page.graphics.drawRectangle({ x, y, width, height }, borderPen, backgroundBrush);
        page.graphics.drawImage(image, { x: x + 10, y: y + 10, width: width - 20, height: height - 20 });
    }
    // Draws the poster image into the normal appearance of a media annotation.
    function drawMediaAppearance(graphics: any, image: PdfBitmap, borderPen: PdfPen, width: number, height: number): void {
        graphics.drawRectangle({ x: 0, y: 0, width, height }, borderPen, new PdfBrush({ r: 255, g: 255, b: 255 }));
        graphics.drawImage(image, { x: 10, y: 10, width: width - 20, height: height - 20 });
    }
    // Fetches a binary resource and returns it as raw bytes.
    async function readInputData(fileUrl: string, fileName: string): Promise<Uint8Array> {
        const response: Response = await fetch(fileUrl, { cache: 'no-cache' });
        if (!response.ok) {
            throw new Error('Unable to load ' + fileName + ': ' + response.status + ' ' + response.statusText);
        }
        return new Uint8Array(await response.arrayBuffer());
    }
    // Decodes the MP3 audio into 16-bit PCM data for the sound annotation.
    async function createSoundAnnotationData(mp3Data: Uint8Array): Promise<{ data: Uint8Array, rate: number, channels: PdfSoundChannels, bits: number, encoding: PdfSoundEncoding, fileName: string }> {
        const audioContext: AudioContext = new AudioContext();
        try {
            const inputBuffer: ArrayBuffer = mp3Data.buffer.slice(mp3Data.byteOffset, mp3Data.byteOffset + mp3Data.byteLength) as ArrayBuffer;
            const audioBuffer: AudioBuffer = await audioContext.decodeAudioData(inputBuffer);
            const numberOfChannels: number = Math.min(audioBuffer.numberOfChannels, 2);
            return {
                data: createPcmData(audioBuffer, numberOfChannels),
                rate: audioBuffer.sampleRate,
                channels: numberOfChannels > 1 ? PdfSoundChannels.Stereo : PdfSoundChannels.Mono,
                bits: 16,
                encoding: PdfSoundEncoding.Signed,
                fileName: 'Sound.raw'
            };
        } finally {
            await audioContext.close();
        }
    }
    // Converts an audio buffer into interleaved 16-bit big-endian PCM bytes.
    function createPcmData(audioBuffer: AudioBuffer, numberOfChannels: number): Uint8Array {
        const sampleCount: number = audioBuffer.length;
        const output: ArrayBuffer = new ArrayBuffer(sampleCount * numberOfChannels * 2);
        const view: DataView = new DataView(output);
        const channels: Float32Array[] = [];
        for (let channelIndex: number = 0; channelIndex < numberOfChannels; channelIndex++) {
            channels.push(audioBuffer.getChannelData(channelIndex));
        }
        let offset: number = 0;
        for (let sampleIndex: number = 0; sampleIndex < sampleCount; sampleIndex++) {
            for (let channelIndex: number = 0; channelIndex < numberOfChannels; channelIndex++) {
                const sample: number = Math.max(-1, Math.min(1, channels[channelIndex][sampleIndex]));
                const pcmValue: number = sample < 0 ? sample * 0x8000 : sample * 0x7fff;
                view.setInt16(offset, pcmValue, false);
                offset += 2;
            }
        }
        return new Uint8Array(output);
    }
    // Flattens a user-selected PDF file.
    async function flattenUploadedPdf(): Promise<void> {
        hideNote();
        try {
            const fileElement: HTMLInputElement | null = document.getElementById('file') as HTMLInputElement | null;
            if (!fileElement || !fileElement.files || !fileElement.files.length) {
                showNote('Please select a PDF file to flatten.');
                return;
            }
            const file: File = fileElement.files[0];
            const bytes: Uint8Array = new Uint8Array(await file.arrayBuffer());
            const pdfDocument: PdfDocument = new PdfDocument(bytes);
            pdfDocument.flatten = true;
            pdfDocument.save('AnnotationFlatten.pdf');
            pdfDocument.destroy();
        } catch (error: any) {
            showNote(error?.message || 'Error while flattening PDF.');
        }
    }
    // Returns the stroke points of the ink annotation handwriting.
    function createInkPoints(): Array<{ x: number; y: number }> {
        return [
            { x: 72.919, y: 136.376 }, { x: 72.264, y: 136.376 }, { x: 62.446, y: 142.922 },
            { x: 61.137, y: 142.922 }, { x: 55.901, y: 139.649 }, { x: 55.246, y: 138.34 },
            { x: 54.592, y: 132.449 }, { x: 54.592, y: 127.867 }, { x: 55.901, y: 125.904 },
            { x: 59.828, y: 121.976 }, { x: 63.101, y: 121.322 }, { x: 65.719, y: 122.631 },
            { x: 68.992, y: 125.249 }, { x: 70.301, y: 130.485 }, { x: 71.61, y: 133.104 },
            { x: 72.264, y: 136.376 }, { x: 72.919, y: 140.304 }, { x: 74.883, y: 144.885 },
            { x: 76.192, y: 150.776 }, { x: 76.192, y: 151.431 }, { x: 76.192, y: 152.085 },
            { x: 76.192, y: 158.631 }, { x: 76.192, y: 159.94 }, { x: 75.537, y: 155.358 },
            { x: 74.228, y: 150.122 }, { x: 74.228, y: 146.195 }, { x: 73.574, y: 141.613 },
            { x: 73.574, y: 137.685 }, { x: 74.228, y: 132.449 }, { x: 74.883, y: 128.522 },
            { x: 75.537, y: 124.594 }, { x: 76.192, y: 123.285 }, { x: 76.846, y: 122.631 },
            { x: 80.774, y: 122.631 }, { x: 82.737, y: 123.285 }, { x: 85.355, y: 125.249 },
            { x: 88.628, y: 129.831 }, { x: 89.283, y: 133.104 }, { x: 89.937, y: 137.031 },
            { x: 90.592, y: 140.958 }, { x: 89.937, y: 142.267 }, { x: 86.665, y: 141.613 },
            { x: 85.355, y: 140.304 }, { x: 84.701, y: 138.34 }, { x: 84.701, y: 137.685 },
            { x: 85.355, y: 137.031 }, { x: 87.974, y: 135.722 }, { x: 90.592, y: 136.376 },
            { x: 92.555, y: 137.031 }, { x: 96.483, y: 139.649 }, { x: 98.446, y: 140.958 },
            { x: 101.719, y: 142.922 }, { x: 103.028, y: 142.922 }, { x: 100.41, y: 138.34 },
            { x: 99.756, y: 134.413 }, { x: 99.101, y: 131.14 }, { x: 99.101, y: 128.522 },
            { x: 99.756, y: 127.213 }, { x: 101.065, y: 125.904 }, { x: 102.374, y: 123.94 },
            { x: 103.683, y: 123.94 }, { x: 107.61, y: 125.904 }, { x: 110.228, y: 129.831 },
            { x: 114.156, y: 135.067 }, { x: 117.428, y: 140.304 }, { x: 119.392, y: 143.576 },
            { x: 121.356, y: 144.231 }, { x: 122.665, y: 144.231 }, { x: 123.974, y: 142.267 },
            { x: 126.592, y: 139.649 }, { x: 127.247, y: 140.304 }, { x: 126.592, y: 142.922 },
            { x: 124.628, y: 143.576 }, { x: 122.01, y: 142.922 }, { x: 118.083, y: 141.613 },
            { x: 114.81, y: 136.376 }, { x: 114.81, y: 131.14 }, { x: 113.501, y: 127.213 },
            { x: 114.156, y: 125.904 }, { x: 118.083, y: 125.904 }, { x: 120.701, y: 126.558 },
            { x: 123.319, y: 130.485 }, { x: 125.283, y: 136.376 }, { x: 125.937, y: 140.304 },
            { x: 125.937, y: 142.922 }, { x: 126.592, y: 143.576 }, { x: 125.937, y: 135.722 },
            { x: 125.937, y: 131.794 }, { x: 125.937, y: 131.14 }, { x: 127.247, y: 129.176 },
            { x: 129.21, y: 127.213 }, { x: 131.828, y: 127.213 }, { x: 134.447, y: 128.522 },
            { x: 136.41, y: 136.376 }, { x: 139.028, y: 150.122 }, { x: 141.647, y: 162.558 },
            { x: 140.992, y: 163.213 }, { x: 138.374, y: 160.595 }, { x: 135.756, y: 153.395 },
            { x: 135.101, y: 148.158 }, { x: 134.447, y: 140.304 }, { x: 134.447, y: 130.485 },
            { x: 133.792, y: 124.594 }, { x: 133.792, y: 115.431 }, { x: 133.792, y: 110.194 },
            { x: 133.792, y: 105.612 }, { x: 134.447, y: 105.612 }, { x: 137.065, y: 110.194 },
            { x: 137.719, y: 116.74 }, { x: 139.028, y: 120.013 }, { x: 139.028, y: 123.94 },
            { x: 137.719, y: 127.213 }, { x: 135.756, y: 130.485 }, { x: 134.447, y: 130.485 },
            { x: 133.792, y: 130.485 }, { x: 137.719, y: 131.794 }, { x: 141.647, y: 135.722 },
            { x: 146.883, y: 142.922 }, { x: 152.774, y: 153.395 }, { x: 153.428, y: 159.286 },
            { x: 150.156, y: 159.94 }, { x: 147.537, y: 156.667 }, { x: 146.883, y: 148.813 },
            { x: 146.883, y: 140.958 }, { x: 146.883, y: 134.413 }, { x: 146.883, y: 125.904 },
            { x: 145.574, y: 118.703 }, { x: 145.574, y: 114.776 }, { x: 145.574, y: 112.158 },
            { x: 146.228, y: 111.503 }, { x: 147.537, y: 111.503 }, { x: 148.192, y: 112.158 },
            { x: 150.156, y: 112.812 }, { x: 150.81, y: 113.467 }, { x: 152.119, y: 114.776 },
            { x: 154.083, y: 117.394 }, { x: 155.392, y: 119.358 }, { x: 156.701, y: 120.667 },
            { x: 157.356, y: 121.976 }, { x: 156.701, y: 121.322 }, { x: 156.047, y: 120.013 },
            { x: 155.392, y: 119.358 }, { x: 154.083, y: 117.394 }, { x: 154.083, y: 116.74 },
            { x: 152.774, y: 114.776 }, { x: 152.119, y: 114.121 }, { x: 150.81, y: 113.467 },
            { x: 149.501, y: 113.467 }, { x: 147.537, y: 112.158 }, { x: 146.883, y: 112.158 },
            { x: 145.574, y: 111.503 }, { x: 144.919, y: 112.158 }, { x: 144.265, y: 114.121 },
            { x: 144.265, y: 115.431 }, { x: 144.265, y: 116.74 }, { x: 144.265, y: 117.394 },
            { x: 144.265, y: 118.049 }, { x: 144.919, y: 118.703 }, { x: 145.574, y: 120.667 },
            { x: 146.228, y: 122.631 }, { x: 147.537, y: 123.285 }, { x: 147.537, y: 124.594 },
            { x: 148.192, y: 125.904 }, { x: 147.537, y: 128.522 }, { x: 147.537, y: 129.176 },
            { x: 147.537, y: 130.485 }, { x: 147.537, y: 132.449 }, { x: 147.537, y: 134.413 },
            { x: 147.537, y: 136.376 }, { x: 147.537, y: 138.34 }, { x: 147.537, y: 138.994 },
            { x: 145.574, y: 138.994 }, { x: 142.956, y: 138.252 }
        ];
    }
    (window as any).createAndSavePdf = createAndSavePdf;
    (window as any).flattenUploadedPdf = flattenUploadedPdf;
};
