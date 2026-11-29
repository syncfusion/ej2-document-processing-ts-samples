import { loadCultureFiles } from '../common/culture-loader';
import { Button } from '@syncfusion/ej2-buttons';
import { Workbook, BorderStyle } from '@syncfusion/ej2-xlsx';
import type { Border } from '@syncfusion/ej2-xlsx';

/** Accent color used across the report: Syncfusion blue. */
const ACCENT: string = '0070C0';
/** Light blue band used behind the employee-details block. */
const LIGHT_BAND: string = 'DEEAF6';
/** Neutral gray for secondary text. */
const GRAY_TEXT: string = '595959';

/** The cycle image shipped with the sample, next to this TS file. */
const IMAGE_URL: string = 'https://document.syncfusion.com/content/excel-resources/AdventureCycle.jpg';
type BorderEdge = Border['left'];
/** Thin border edge in the accent color. */
function thinEdge(): BorderEdge {
    return { style: BorderStyle.Thin, color: { rgb: 'B4C6E7' } };
}

/** A box border (all four edges) used by the expense table cells. */
function boxBorder(): Border {
    return { left: thinEdge(), right: thinEdge(), top: thinEdge(), bottom: thinEdge() };
}

/** Fetch the sample image as raw bytes for embedding into the workbook. */
async function fetchImageBytes(url: string): Promise<Uint8Array> {
    const response: Response = await fetch(url, { cache: 'no-cache' });
    if (!response.ok) {
        throw new Error(`Failed to load ${url}: ${response.status} ${response.statusText}`);
    }
    return new Uint8Array(await response.arrayBuffer());
}

(window as any).default = (): void => {
    loadCultureFiles();
    let button: Button = new Button();
    button.appendTo('#gettingstartedbtn');
    button.element.onclick = async (): Promise<void> => {
        // Load the picture bytes first, so the report is only built when the
        // image is guaranteed to be available.
        const imageBytes: Uint8Array = await fetchImageBytes(IMAGE_URL);

        // Create a new workbook - the workbook contains one sheet named 'Sheet1'
        let workbook: Workbook = Workbook.create();
        // Access the first worksheet
        let sheet = workbook.activeSheet;
        // A clean report canvas: hide gridlines and zero placeholders
        sheet.isGridLinesVisible = false;

        // Report page geometry. Columns measured in Excel character units,
        // rows in points (72 pt = 1 inch).
        sheet.setColumnWidth(1, 30);
        sheet.setColumnWidth(2, 30);
        sheet.setColumnWidth(3, 30);
        sheet.setColumnWidth(4, 30);
        sheet.setRowHeight(2, 40);
        sheet.setRowHeight(9, 24);

        // Merge the title across the width of the report
        sheet.range('A2:D2').merge();

        // Report title
        sheet.cell('A2').value = 'EXPENSE REPORT';
        sheet.cell('A2').style = {
            font: { name: 'Verdana', bold: true, size: 28, color: { rgb: ACCENT } },
            alignment: { horizontal: 'center', vertical: 'center' }
        };

        // Adventure Cycle Works banner picture, floating over the employee
        // details block (C4:D7). 223x72 points keeps the 1316x425 pixel
        // aspect ratio; the sheet keeps a one-cell anchor at C4.
        sheet.addImage(imageBytes, 4, 3, 223, 72);

        // Employee details block. Labels in gray; values right-aligned.
        // B6 (date) and B7 (rate) still carry their own number formats below.
        sheet.cell('A4').value = 'Employee';
        sheet.cell('B4').value = 'Roger Federer';
        sheet.cell('A5').value = 'Department';
        sheet.cell('B5').value = 'Administration';
        for (let row: number = 4; row <= 7; row++) {
            for (let col: number = 1; col <= 2; col++) {
                sheet.cell(row, col).style = {
                    font: { name: 'Verdana', bold: col === 1, size: 11, color: { rgb: col === 1 ? GRAY_TEXT : '404040' } },
                    fill: { type: 'pattern', patternType: 'solid', fgColor: { rgb: LIGHT_BAND } },
                    alignment: { horizontal: col === 1 ? 'left' : 'right', vertical: 'center' }
                };
            }
        }

        // Week ending - a date cell with its own display format
        sheet.cell('A6').value = 'Week Ending';
        sheet.cell('B6').dateTime = new Date(2012, 9, 20);
        sheet.cell('B6').numberFormat = 'm/d/yyyy';

        // Mileage rate - a currency cell
        sheet.cell('A7').value = 'Mileage Rate';
        sheet.cell('B7').number = 0.70;
        sheet.cell('B7').numberFormat = '$#,##0.00';

        // The expense table body uses Verdana 11pt text, alternating row
        // banding, and a thin boxed border around every table cell.
        for (let row: number = 9; row <= 20; row++) {
            let banded: boolean = row > 9 && (row - 9) % 2 === 0;
            for (let col: number = 1; col <= 4; col++) {
                sheet.cell(row, col).style = {
                    font: { name: 'Verdana', size: 11, color: { rgb: GRAY_TEXT } },
                    fill: { type: 'pattern', patternType: 'solid', fgColor: { rgb: banded ? 'F2F7FC' : 'FFFFFF' } },
                    border: boxBorder(),
                    alignment: { horizontal: col === 1 ? 'left' : 'right', vertical: 'center' }
                };
            }
        }

        // Day column headers with a blue band and white bold text
        sheet.cell('A9').value = 'Expenses';
        sheet.cell('B9').value = 'Day 1';
        sheet.cell('C9').value = 'Day 2';
        sheet.cell('D9').value = 'Day 3';
        for (let col: number = 1; col <= 4; col++) {
            sheet.cell(9, col).style = {
                font: { name: 'Verdana', bold: true, size: 11, color: { rgb: 'FFFFFF' } },
                fill: { type: 'pattern', patternType: 'solid', fgColor: { rgb: ACCENT } },
                border: boxBorder(),
                alignment: { horizontal: col === 1 ? 'left' : 'right', vertical: 'center' }
            };
        }

        // Expense labels down the first column
        let labels: string[] = ['Miles Driven', 'Miles Reimbursement', 'Parking and Tolls', 'Auto Rental',
            'Lodging', 'Breakfast', 'Lunch', 'Dinner', 'Snacks', 'Others', 'Total'];
        for (let i: number = 0; i < labels.length; i++) {
            sheet.cell(10 + i, 1).value = labels[i];
        }

        // Day 1 expenses. Miles driven is a plain number; the reimbursement row
        // multiplies the mileage rate by the miles driven; every other expense
        // and the total is currency formatted.
        sheet.cell('B10').number = 100;
        sheet.cell('B11').formula = '=(B7*B10)';
        let day1: number[] = [0, 0, 0, 9, 12, 13, 9.5, 0];
        for (let i: number = 0; i < day1.length; i++) {
            sheet.cell(12 + i, 2).number = day1[i];
        }
        sheet.cell('B20').formula = '=SUM(B11:B19)';
        for (let row: number = 11; row <= 20; row++) {
            sheet.cell(row, 2).numberFormat = '$#,##0.00';
        }

        // Day 2 expenses
        sheet.cell('C10').number = 145;
        sheet.cell('C11').formula = '=(B7*C10)';
        let day2: number[] = [15, 0, 45, 9, 12, 15, 7, 0];
        for (let i: number = 0; i < day2.length; i++) {
            sheet.cell(12 + i, 3).number = day2[i];
        }
        sheet.cell('C20').formula = '=SUM(C11:C19)';
        for (let row: number = 11; row <= 20; row++) {
            sheet.cell(row, 3).numberFormat = '$#,##0.00';
        }

        // Day 3 expenses
        sheet.cell('D10').number = 113;
        sheet.cell('D11').formula = '=(B7*D10)';
        let day3: number[] = [17, 8, 45, 7, 11, 16, 7, 5];
        for (let i: number = 0; i < day3.length; i++) {
            sheet.cell(12 + i, 4).number = day3[i];
        }
        sheet.cell('D20').formula = '=SUM(D11:D19)';
        for (let row: number = 11; row <= 20; row++) {
            sheet.cell(row, 4).numberFormat = '$#,##0.00';
        }

        // Total row in a blue band with white bold text
        sheet.cell(20, 1).value = 'Total';
        for (let col: number = 1; col <= 4; col++) {
            sheet.cell(20, col).style = {
                font: { name: 'Verdana', bold: true, size: 11, color: { rgb: 'FFFFFF' } },
                fill: { type: 'pattern', patternType: 'solid', fgColor: { rgb: ACCENT } },
                border: {
                    left: { style: BorderStyle.Thin, color: { rgb: ACCENT } },
                    right: { style: BorderStyle.Thin, color: { rgb: ACCENT } },
                    top: { style: BorderStyle.Medium, color: { rgb: ACCENT } },
                    bottom: { style: BorderStyle.Medium, color: { rgb: ACCENT } }
                },
                alignment: { horizontal: col === 1 ? 'left' : 'right', vertical: 'center' }
            };
        }

        // Save the workbook bytes and download the workbook as an XLSX file
        workbook.save().then((bytes: Uint8Array): void => {
            let blob: Blob = new Blob([bytes.slice().buffer as ArrayBuffer], {
                type: 'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet'
            });
            let a: HTMLAnchorElement = document.createElement('a');
            a.href = URL.createObjectURL(blob);
            a.download = 'GettingStarted.xlsx';
            document.body.appendChild(a);
            a.click();
            document.body.removeChild(a);
            URL.revokeObjectURL(a.href);
        });
    };
};