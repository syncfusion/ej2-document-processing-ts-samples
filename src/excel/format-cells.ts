import { loadCultureFiles } from '../common/culture-loader';
import { Button } from '@syncfusion/ej2-buttons';
import { BorderStyle, Workbook } from '@syncfusion/ej2-xlsx';
import type { Border } from '@syncfusion/ej2-xlsx';

const ACCENT: string = '395D94';
const REPORT_FILL: string = 'C6D7EF';
const NOTE_FILL: string = 'E7EBF7';
const EMPLOYEE_IMAGE_URL: string = 'https://document.syncfusion.com/content/excel-resources/EMPID1.png';
type BorderEdge = Border['left'];

async function fetchImageBytes(url: string): Promise<Uint8Array> {
    const response: Response = await fetch(url, { cache: 'no-cache' });
    if (!response.ok) {
        throw new Error(`Failed to load employee image: ${response.status} ${response.statusText}`);
    }
    return new Uint8Array(await response.arrayBuffer());
}

function mediumEdge(): BorderEdge {
    return { style: BorderStyle.Medium, color: { rgb: '000000' } };
}

function boxBorder(): Border {
    return { left: mediumEdge(), right: mediumEdge(), top: mediumEdge(), bottom: mediumEdge() };
}

function downloadWorkbook(bytes: Uint8Array): void {
    let blob: Blob = new Blob([bytes.slice().buffer as ArrayBuffer], {
        type: 'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet'
    });
    let link: HTMLAnchorElement = document.createElement('a');
    link.href = URL.createObjectURL(blob);
    link.download = 'FormatCells.xlsx';
    document.body.appendChild(link);
    link.click();
    document.body.removeChild(link);
    URL.revokeObjectURL(link.href);
}

(window as any).default = (): void => {
    loadCultureFiles();
    let button: Button = new Button();
    button.appendTo('#formatcellsbtn');
    button.element.onclick = async (): Promise<void> => {
        const errorMessage: HTMLElement = document.getElementById('formatcells-error') as HTMLElement;
        errorMessage.style.display = 'none';
        errorMessage.textContent = '';

        try {
            const imageBytes: Uint8Array = await fetchImageBytes(EMPLOYEE_IMAGE_URL);
            let workbook: Workbook = Workbook.create();
            let sheet = workbook.activeSheet;
            sheet.isGridLinesVisible = false;

            sheet.setColumnWidth(1, 2.29);
            sheet.setColumnWidth(2, 1);
            sheet.setColumnWidth(3, 1);
            sheet.setColumnWidth(4, 15);
            sheet.setColumnWidth(5, 5);
            sheet.setColumnWidth(8, 25);
            sheet.setColumnWidth(10, 2.29);
            sheet.setRowHeight(3, 30);
            sheet.setRowHeight(27, 66);

            for (let row: number = 9; row <= 29; row++) {
                for (let column: number = 2; column <= 9; column++) {
                    sheet.cell(row, column).style = {
                        fill: { type: 'pattern', patternType: 'solid', fgColor: { rgb: REPORT_FILL } }
                    };
                }
            }
            for (let row: number = 7; row <= 30; row++) {
                sheet.cell(row, 1).style = {
                    fill: { type: 'pattern', patternType: 'solid', fgColor: { rgb: ACCENT } }
                };
                sheet.cell(row, 10).style = {
                    fill: { type: 'pattern', patternType: 'solid', fgColor: { rgb: ACCENT } }
                };
            }
            for (let column: number = 1; column <= 10; column++) {
                sheet.cell(30, column).style = {
                    fill: { type: 'pattern', patternType: 'solid', fgColor: { rgb: ACCENT } }
                };
            }

            sheet.range('D3:F3').merge();
            sheet.cell('D3').text = 'Employee Report';
            sheet.cell('D3').style = {
                alignment: { horizontal: 'center', vertical: 'center' },
                font: { name: 'Arial', bold: true, italic: true, size: 16, color: { rgb: '822E1B' }, underline: 'double' }
            };
            let titleFont = workbook.createFont();
            titleFont.name = 'Arial';
            titleFont.size = 16;
            titleFont.bold = true;
            titleFont.italic = true;
            titleFont.color = { rgb: '822E1B' };
            titleFont.underline = 'double';
            sheet.cell('D3').richText.characters(0, 14).font = titleFont;

            sheet.range('B7:J8').merge();
            sheet.cell('B7').text = 'Antony Jose';
            sheet.cell('B7').style = {
                font: { name: 'Arial', size: 12, bold: true, color: { rgb: 'FFFFFF' } },
                fill: { type: 'pattern', patternType: 'solid', fgColor: { rgb: ACCENT } },
                alignment: { horizontal: 'left', vertical: 'center', indent: 6, readingOrder: 1 }
            };

            sheet.range('C10:D17').merge();
            sheet.addImage(imageBytes, 10, 3, 90, 120);

            const reportCellStyle = {
                fill: { type: 'pattern' as const, patternType: 'solid' as const, fgColor: { rgb: REPORT_FILL } }
            };
            let labels: string[] = ['Name', 'Title', 'Birth Date', 'Hire date', 'Home phone', 'Extension', 'Home address', 'Salary'];
            let values: string[] = ['Antony Jose', 'Sales Manager', '', '', '(206) 555-3412', '', '722 Moss Bay Blvd', ''];
            for (let i: number = 0; i < labels.length; i++) {
                let row: number = 10 + i * 2;
                sheet.cell(row, 6).text = labels[i];
                sheet.cell(row, 8).text = values[i];
                sheet.cell(row, 6).style = {
                    font: { name: 'Arial', size: 10, bold: true, color: { rgb: '404040' } },
                    alignment: { horizontal: 'right', vertical: 'center' },
                    ...reportCellStyle
                };
                sheet.cell(row, 8).style = {
                    ...reportCellStyle,
                    alignment: { horizontal: 'left', vertical: 'center' },
                    border: boxBorder()
                };
            }

            sheet.cell('H20').number = 3355;
            sheet.cell('H14').text = '03/08/1963';
            sheet.cell('H16').text = '04/01/1992';
            sheet.cell('H24').text = '$5,000';

            sheet.range('F27:H28').merge();
            sheet.cell('F27').text = 'Antony Jose graduated from St. Andrews University, Scotland, with a BSC degree in 1976. Upon joining the company as a sales representative in 1992, he spent 6 months in an orientation program at the Seattle office and then returned to his permanent post in London. He was promoted to sales manager in March 1993.';
            sheet.cell('F27').style = {
                font: { name: 'Arial', size: 9, color: { rgb: '404040' } },
                fill: { type: 'pattern', patternType: 'solid', fgColor: { rgb: NOTE_FILL } },
                alignment: { horizontal: 'left', vertical: 'center', wrapText: true }
            };

            let bytes: Uint8Array = await workbook.save();
            downloadWorkbook(bytes);
        } catch (error) {
            errorMessage.textContent = error instanceof Error ? error.message : 'Unable to generate the Excel workbook.';
            errorMessage.style.display = 'inline';
            console.error('Failed to generate the Format Cells workbook.', error);
        }
    };
};
