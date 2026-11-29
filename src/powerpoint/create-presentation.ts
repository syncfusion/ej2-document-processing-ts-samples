import { loadCultureFiles } from '../common/culture-loader';
import { Button } from '@syncfusion/ej2-buttons';
import { 
  Presentation, 
  SlideLayoutType, 
  HorizontalAlignmentType, 
  TextSpacingType 
} from '@syncfusion/ej2-pptx';

const IMAGE_URL1: string =
  'https://document.syncfusion.com/content/powerpoint-resources/cycleLogo.jpg';
const IMAGE_URL2: string =
  'https://document.syncfusion.com/content/powerpoint-resources/adventure.png';

/** Fetch the sample image as raw bytes for embedding into the workbook. */
async function fetchBytes(url: string): Promise<Uint8Array> {
    const response: Response = await fetch(url, { cache: 'no-cache' });
    if (!response.ok) {
        throw new Error(`Failed to load ${url}: ${response.status} ${response.statusText}`);
    }
    return new Uint8Array(await response.arrayBuffer());
}
async function createAndDownloadPresentation() {
  // Create a presentation instance.
  const presentation = Presentation.create();

   // Fetch images.
   const cycleLogo: Uint8Array = await fetchBytes(IMAGE_URL1);
   const adventure: Uint8Array = await fetchBytes(IMAGE_URL2);

  // =========================================================================
  // SLIDE 1: Blank Layout (Title + Body Paragraphs + Logo Picture)
  // =========================================================================
  const firstSlide = presentation.slides.add({ layout: SlideLayoutType.Blank });
 
  // --- Title Text Box ---
  const titleBox1 = firstSlide.shapes.addTextBox({
    bounds: {
      x: 55,
      y: 23,
      width: 853,
      height: 72,
    },
  });
 
  const titlePara1 = titleBox1.textBody.addParagraph();
  titlePara1.horizontalAlignment = HorizontalAlignmentType.Center;
  const titleText1 = titlePara1.addTextPart('Adventure Works Cycles');
  titleText1.font.fontSize = 36;
 
  // --- Body Text Box ---
  const contentBox = firstSlide.shapes.addTextBox({
    bounds: {
      x: 66,
      y: 132,
      width: 543,
      height: 350,
    },
  });
 
  // Paragraph 1
  const para1 = contentBox.textBody.addParagraph();
  para1.firstLineIndent = -22;
  para1.lineSpacing = { type: TextSpacingType.Points, value: 38 };
  para1.spaceBefore = { type: TextSpacingType.Points, value: 10 };
  para1.addTextPart(
    'Adventure Works Cycles, the fictitious company on which the Adventure Works sample databases are based, is a large, multinational manufacturing company.'
  );
 
  // Paragraph 2
  const para2 = contentBox.textBody.addParagraph();
  para2.firstLineIndent = -22;
  para2.lineSpacing = { type: TextSpacingType.Points, value: 38 };
  para2.spaceBefore = { type: TextSpacingType.Points, value: 10 };
  para2.addTextPart(
    'The company manufactures and sells metal and composite bicycles to North American, European, and Asian commercial markets. While its base operation is located in Bothell, Washington, with 290 employees, several regional sales teams are located throughout their market base.'
  );
 
  // --- Picture on Slide 1 ---
    firstSlide.shapes.addPicture({
      data: cycleLogo,
      bounds: {
        x: 620,
        y: 246,
        width: 328,
        height: 123,
      },
    });
 
  // =========================================================================
  // SLIDE 2:
  // =========================================================================
  const secondSlide = presentation.slides.add({ layout: SlideLayoutType.Blank });
 
  // --- Title Text Box ---
  const titleBox2 = secondSlide.shapes.addTextBox({
    bounds: {
      x: 62,
      y: 22,
      width: 830,
      height: 66,
    },
  });
 
  const titlePara2 = titleBox2.textBody.addParagraph();
  titlePara2.horizontalAlignment = HorizontalAlignmentType.Center;
  const titleText2 = titlePara2.addTextPart('About Adventure Works Cycles');
  titleText2.font.fontName = 'Calibri';
  titleText2.font.fontSize = 40;
 
  // --- Picture on Slide 2 ---
    secondSlide.shapes.addPicture({
      data: adventure,
      bounds: {
        x: 172,
        y: 155,
        width: 643,
        height: 256,
      },
    });
 
  // =========================================================================
  // Save & Download
  // =========================================================================
  await presentation.save('CreatePresentation.pptx');
}

// Initialize the button and attach click handler
(window as any).default = (): void => {
  loadCultureFiles();
  const button: Button = new Button();
  button.appendTo('#imageBtn');
  button.element.onclick = (): void => {
    createAndDownloadPresentation();
  };
};