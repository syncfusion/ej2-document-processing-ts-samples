import { loadCultureFiles } from '../common/culture-loader';
import { Button } from '@syncfusion/ej2-buttons';
import { Workbook } from '@syncfusion/ej2-xlsx';

const products: { name: string; quarters: number[] }[] = [
    { name: 'Alfreds Futterkiste', quarters: [744.6, 162.56, 5079.6, 1249.2] },
    { name: 'Antonio Moreno Taqueria', quarters: [5079.6, 1249.2, 943.89, 349.6] },
    { name: 'Around the Horn', quarters: [1267.5, 1062.5, 744.6, 162.56] },
    { name: 'Bon app', quarters: [1418, 756, 1267.5, 1062.5] },
    { name: 'Eastern Connection', quarters: [4728, 4547.92, 1418, 756] },
    { name: 'Ernst Handel', quarters: [943.89, 349.6, 4728, 4547.92] }
];
const CURRENCY_NUMBER_FORMAT: string = '_($* #,##0.00_);_($* (#,##0.00);_($* " - "??_);_(@_)';

(window as any).default = (): void => {
    loadCultureFiles();
    const button: Button = new Button();
    let isGenerating: boolean = false;
    button.appendTo('#tablesbtn');
    button.element.onclick = async (): Promise<void> => {
        if (isGenerating) {
            return;
        }
        isGenerating = true;
        button.disabled = true;

        try {
        const workbook: Workbook = Workbook.create();
        const sheet = workbook.activeSheet;
        const headers: string[] = ['Products', 'Qtr1', 'Qtr2', 'Qtr3', 'Qtr4'];

        for (let column: number = 0; column < headers.length; column++) {
            sheet.cell(1, column + 1).value = headers[column];
        }
        for (let row: number = 0; row < products.length; row++) {
            sheet.cell(row + 2, 1).value = products[row].name;
            for (let column: number = 0; column < products[row].quarters.length; column++) {
                sheet.cell(row + 2, column + 2).number = products[row].quarters[column];
            }
        }

        const table = sheet.tables.add('Table1', 'A1:E7');
        table.totalsRowEnabled = true;
        table.totalsRowShown = true;
        table.columns[0].totalsRowLabel = 'Total';
        for (let column: number = 1; column < table.columns.length; column++) {
            table.columns[column].totalsRowFunction = 'sum';
        }

        const customStyle: boolean = (document.getElementById('customStyle') as HTMLInputElement).checked;
        if (customStyle) {
            table.style = undefined;
            sheet.cell('A1').style = {
                font: { bold: true, color: { rgb: 'FFFFFF' } },
                fill: { type: 'pattern', patternType: 'solid', fgColor: { rgb: '0070C0' } }
            };
            for (let row: number = 2; row <= 7; row++) {
                sheet.cell(row, 1).style = { font: { color: { rgb: '808080' } } };
                for (let column: number = 2; column <= 4; column += 2) {
                    sheet.cell(row, column).style = {
                        fill: { type: 'pattern', patternType: 'solid', fgColor: { rgb: 'D9E1F2' } }
                    };
                }
            }
            for (let column: number = 1; column <= 5; column++) {
                sheet.cell(8, column).style = {
                    font: { bold: true, color: { rgb: 'FFFFFF' } },
                    fill: { type: 'pattern', patternType: 'solid', fgColor: { rgb: '0070C0' } }
                };
            }
        } else {
            table.style = {
                name: 'TableStyleMedium9',
                showFirstColumn: true,
                showLastColumn: false,
                showRowStripes: true,
                showColumnStripes: true
            };
        }

        for (let row: number = 2; row <= 8; row++) {
            for (let column: number = 2; column <= 5; column++) {
                sheet.cell(row, column).numberFormat = CURRENCY_NUMBER_FORMAT;
            }
        }
        sheet.setColumnWidth(1, 30);
        for (let column: number = 2; column <= 5; column++) {
            sheet.setColumnWidth(column, 14);
        }

        const bytes: Uint8Array = await workbook.save();
        const blob: Blob = new Blob([bytes.slice().buffer as ArrayBuffer], {
            type: 'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet'
        });
        const link: HTMLAnchorElement = document.createElement('a');
        link.href = URL.createObjectURL(blob);
        link.download = 'Tables.xlsx';
        document.body.appendChild(link);
        link.click();
        document.body.removeChild(link);
        URL.revokeObjectURL(link.href);
        } finally {
            button.disabled = false;
            isGenerating = false;
        }
    };
};