import { loadCultureFiles } from '../common/culture-loader';
import { Button } from '@syncfusion/ej2-buttons';
import {
    BorderStyle,
    ChartType,
    Workbook
} from '@syncfusion/ej2-xlsx';
import type { CellStyle } from '@syncfusion/ej2-xlsx';

const CATEGORIES: string[] = [
    'Venue',
    'Seating & Decor',
    'Technical team',
    'Performers',
    "Performer's transport",
    "Performer's stay",
    'Marketing'
];
const EXPECTED_COSTS: number[] = [16250, 1600, 1000, 12400, 3000, 4500, 3000];
const ACTUAL_COSTS: number[] = [17500, 1828, 800, 14000, 2600, 4464, 2700];
const HEADER_FILL: string = 'D9E1F2';
const TOTAL_FILL: string = '8EA9DB';
const GRID_BORDER: string = 'BFBFBF';
const COLUMN_WIDTHS: number[] = [19.86, 14.38, 12.98, 25, 8.82];
const ROW_HEIGHT: number = 20.2;
const CHART_END_ROW_HEIGHT: number = 53;

function applyStyle(sheet: ReturnType<Workbook['sheet']>, addresses: string[], style: CellStyle): void {
    for (const address of addresses) {
        sheet.cell(address).style = style;
    }
}

function columnWidthInPoints(widthChars: number): number {
    const widthPixels: number = Math.floor(((256 * widthChars + Math.floor(128 / 7)) / 256) * 7);
    return widthPixels * 0.75;
}

function downloadWorkbook(bytes: Uint8Array): void {
    const blob: Blob = new Blob([bytes.slice().buffer as ArrayBuffer], {
        type: 'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet'
    });
    const link: HTMLAnchorElement = document.createElement('a');
    link.href = URL.createObjectURL(blob);
    link.download = 'ExpenseReport.xlsx';
    document.body.appendChild(link);
    link.click();
    document.body.removeChild(link);
    URL.revokeObjectURL(link.href);
}

function createExpenseReport(): Workbook {
    const workbook: Workbook = Workbook.create();
    const sheet = workbook.activeSheet;
    sheet.name = 'Budget';
    sheet.isGridLinesVisible = false;

    COLUMN_WIDTHS.forEach((width: number, index: number): void => {
        sheet.setColumnWidth(index + 1, width);
    });
    for (let row: number = 1; row <= 18; row++) {
        sheet.setRowHeight(row, ROW_HEIGHT);
    }
    sheet.setRowHeight(9, CHART_END_ROW_HEIGHT);

    const headerStyle: CellStyle = {
        font: { bold: true },
        fill: { type: 'pattern', patternType: 'solid', fgColor: { rgb: HEADER_FILL } },
        alignment: { horizontal: 'left', vertical: 'center' }
    };
    applyStyle(sheet, ['A10'], headerStyle);
    applyStyle(sheet, ['B10', 'C10', 'D10'], {
        ...headerStyle,
        alignment: { horizontal: 'right', vertical: 'center' }
    });
    applyStyle(sheet, ['A11', 'A12', 'A13', 'A14', 'A15', 'A16', 'A17'], { alignment: { vertical: 'center' } });
    for (let row: number = 11; row <= 17; row++) {
        for (let column: number = 1; column <= 4; column++) {
            sheet.cell(row, column).style = {
                border: { bottom: { style: BorderStyle.Thin, color: { rgb: GRID_BORDER } } }
            };
        }
    }
    applyStyle(sheet, ['A18', 'B18', 'C18'], {
        font: { bold: true },
        fill: { type: 'pattern', patternType: 'solid', fgColor: { rgb: TOTAL_FILL } },
        alignment: { vertical: 'center' }
    });
    applyStyle(sheet, ['D18'], {
        font: { bold: true },
        fill: { type: 'pattern', patternType: 'solid', fgColor: { rgb: TOTAL_FILL } },
        alignment: { vertical: 'center' }
    });

    sheet.cell('A10').value = 'Category';
    sheet.cell('B10').value = 'Expected cost';
    sheet.cell('C10').value = 'Actual Cost';
    sheet.cell('D10').value = 'Difference';

    for (let index: number = 0; index < CATEGORIES.length; index++) {
        const row: number = index + 11;
        sheet.cell(row, 1).value = CATEGORIES[index];
        sheet.cell(row, 2).number = EXPECTED_COSTS[index];
        sheet.cell(row, 3).number = ACTUAL_COSTS[index];
        sheet.cell(row, 4).formula = `=IF(C${row}>B${row},C${row}-B${row},B${row}-C${row})`;
        sheet.cell(row, 2).numberFormat = '$#,###';
        sheet.cell(row, 3).numberFormat = '$#,###';
        sheet.cell(row, 4).numberFormat = '$#,###';
    }
    sheet.cell('A18').value = 'Total';
    sheet.cell('B18').formula = '=SUM(B11:B17)';
    sheet.cell('C18').formula = '=SUM(C11:C17)';
    sheet.cell('D18').formula = '=IF(C18>B18,C18-B18,B18-C18)';
    for (let row: number = 11; row <= 17; row++) {
        for (let column: number = 2; column <= 4; column++) {
            sheet.cell(row, column).numberFormat = '$#,###';
        }
    }
    sheet.cell('D11').numberFormat = '[Red]($#,###)';
    sheet.cell('D12').numberFormat = '[Red]($#,###)';
    sheet.cell('D14').numberFormat = '[Red]($#,###)';
    sheet.cell('A18').numberFormat = '$#,###';
    sheet.cell('B18').numberFormat = '$#,###';
    sheet.cell('C18').numberFormat = '$#,###';
    sheet.cell('D18').numberFormat = '[Red]($#,###)';

    const chart = sheet.addChart(
        ChartType.Pie,
        1,
        1,
        360,
        190,
        'Budget!$A$11:$B$17'
    );
    chart.isSeriesInRows = false;
    chart.chartTitle = 'Event Expenses';
    chart.hasTitle = true;
    chart.chartTitleArea.bold = true;
    chart.chartTitleArea.size = 16;
    chart.chartArea.line.color = undefined;
    chart.chartArea.line.weightPt = undefined;

    return workbook;
}

(window as any).default = (): void => {
    loadCultureFiles();
    const button: Button = new Button();
    button.appendTo('#expensereportbtn');
    button.element.onclick = async (): Promise<void> => {
        const errorMessage: HTMLElement = document.getElementById('expensereport-error') as HTMLElement;
        errorMessage.style.display = 'none';
        errorMessage.textContent = '';
        try {
            const bytes: Uint8Array = await createExpenseReport().save();
            downloadWorkbook(bytes);
        } catch (error) {
            errorMessage.textContent = error instanceof Error ? error.message : 'Unable to generate the expense report workbook.';
            errorMessage.style.display = 'inline';
            console.error('Failed to generate the Expense Report workbook.', error);
        }
    };
};
