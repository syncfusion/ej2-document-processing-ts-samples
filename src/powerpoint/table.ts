import { loadCultureFiles } from '../common/culture-loader';
import { Button } from '@syncfusion/ej2-buttons';
import {
  Presentation,
  HorizontalAlignmentType,
  SlideLayoutType
} from '@syncfusion/ej2-pptx';

async function createAndDownloadTablePresentation() {
  // Create a presentation instance.
  const presentation = Presentation.create();

  // Add a blank slide.
  const slide = presentation.slides.add({layout: SlideLayoutType.Blank});

  // --- Title Text Box ---
  const titleTextBox = slide.shapes.addTextBox({
    bounds: {
      x: 1.17 * 72,
      y: 0,
      width: 11 * 72,
      height: 1.76 * 72,
    },
    name: 'Title',
  });

  const titleTextBody = titleTextBox.textBody;
  const titleParagraph = titleTextBody?.addParagraph();

  if (titleParagraph) {
    titleParagraph.horizontalAlignment = HorizontalAlignmentType.Center;

    const titleTextPart = titleParagraph.addTextPart('TARGET VS PERFORMANCE');
    titleTextPart.font.fontName = 'Arial';
    titleTextPart.font.fontSize = 28;
    titleTextPart.font.bold = true;
  }

  // --- Table ---
  const table = slide.shapes.addTable({
    rows: 10,
    columns: 9,
    title: 'PerformanceTable',
    bounds: {
      x: 0.86 * 72,
      y: 1.33 * 72,
      width: 11.9 * 72,
      height: 5.26 * 72,
    },
  });

  // --- Header Row ---
  const headerValues: string[] = [
    'Month',
    'Product A',
    'Product B',
    'Product C',
    'Product D',
    'Product E',
    'Product F',
    'Average',
    'Target',
  ];

  for (let columnIndex = 0; columnIndex < table.columnCount; columnIndex++) {
    const headerCell = table.getCell(0, columnIndex);

    headerCell.setDirectCellProperties({
      anchor: 'ctr',
    });

    const headerTextBody = headerCell.textBody;
    if (!headerTextBody) {
      continue;
    }

    const headerParagraph = headerTextBody.paragraphs[0] ?? headerTextBody.addParagraph();

    headerParagraph.horizontalAlignment = HorizontalAlignmentType.Center;

    const headerTextPart = headerParagraph.addTextPart(
      headerValues[columnIndex]
    );

    headerTextPart.font.fontName = 'Arial';
    headerTextPart.font.fontSize = 14;
    headerTextPart.font.bold = true;
  }

  // --- Table Data ---
  const salesData: string[][] = [
    ['Jan', '20000', '4200', '8000', '12000', '4700', '15000', '9000', '10000'],
    ['Feb', '30000', '12000', '4200', '14000', '12000', '16000', '12000', '15000'],
    ['Mar', '43000', '30000', '15000', '20000', '15000', '11000', '22000', '20000'],
    ['Apr', '35000', '27000', '21000', '25000', '21000', '14000', '23800', '25000'],
    ['May', '40000', '33000', '26000', '30000', '25000', '17000', '28500', '30000'],
    ['Jun', '50000', '41000', '33000', '36000', '33000', '20000', '35500', '35000'],
    ['Jul', '55000', '45000', '39000', '40000', '37000', '22000', '39700', '40000'],
    ['Aug', '60000', '48000', '42000', '45000', '40000', '25000', '43300', '45000'],
    ['Sep', '63000', '52000', '48000', '48000', '44000', '27000', '46700', '50000'],
  ];

  // Populate table rows.
  for (let rowIndex = 0; rowIndex < salesData.length; rowIndex++) {
    for (let columnIndex = 0; columnIndex < table.columnCount; columnIndex++) {
      const dataCell = table.getCell(rowIndex + 1, columnIndex);

      const cellTextBody = dataCell.textBody;
      if (!cellTextBody) {
        continue;
      }

      const cellParagraph = cellTextBody.paragraphs[0] ?? cellTextBody.addParagraph();

      cellParagraph.horizontalAlignment = HorizontalAlignmentType.Left;

      const cellTextPart = cellParagraph.addTextPart(
        salesData[rowIndex][columnIndex]
      );

      cellTextPart.font.fontName = 'Arial';
      cellTextPart.font.fontSize = 14;
    }
  }

  // Save & Download
  await presentation.save('TablePresentation.pptx');
}

// Initialize the button and attach click handler
(window as any).default = (): void => {
  loadCultureFiles();
  const button: Button = new Button();
  button.appendTo('#tableBtn');
  button.element.onclick = (): void => {
    createAndDownloadTablePresentation();
  };
};