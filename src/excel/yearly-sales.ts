import { loadCultureFiles } from '../common/culture-loader';
import { BorderStyle, ChartFillType, ChartType, LegendPosition, TickMarkType, Workbook } from '@syncfusion/ej2-xlsx';
import { Button } from '@syncfusion/ej2-buttons';
import type { Border, CellStyle, Chart, Worksheet } from '@syncfusion/ej2-xlsx';

const MONTHS: string[] = ['Jan', 'Feb', 'Mar', 'Apr', 'May', 'June', 'Jul', 'Aug', 'Sep', 'Oct', 'Nov', 'Dec'];
const INTERNET_SALES: number[] = [226170, 212259, 181079, 188809, 198195, 235524, 185786, 196745, 164897, 175673, 212896, 325634];
const RESELLER_SALES: number[] = [170234, 189456, 168795, 143567, 163567, 163546, 143787, 149898, 153784, 164289, 172453, 223430];
const UNIT_PRICES: number[] = [202, 204, 191, 223, 203, 185, 198, 196, 220, 218, 299, 185];
const CUSTOMERS: number[] = [1861, 1522, 1410, 1488, 1781, 2155, 1657, 1767, 1448, 1556, 1928, 2956];
const KPI_COLORS: string[] = ['9BC2E6', 'F4B084', 'FFD966', 'A9D08E'];
const GRID_COLOR: string = 'BFBFBF';
const GRAY_TEXT: string = '7F7F7F';
const CHART_COLUMN_WIDTHS: number[] = [3.44, 11, 11, 0.92, 11, 11, 3.44];
type BorderEdge = Border['left'];

function edge(): BorderEdge {
    return { style: BorderStyle.Thin, color: { rgb: GRID_COLOR } };
}

function cardBorder(bottom: boolean): Border {
    return {
        left: edge(),
        right: edge(),
        ...(bottom ? { bottom: edge() } : { top: edge() })
    };
}

function styleCells(sheet: Worksheet, addresses: string[], style: CellStyle): void {
    for (const address of addresses) {
        sheet.cell(address).style = style;
    }
}

function applyCardStyle(sheet: Worksheet, addresses: string[], color: string, label: boolean, numberFormat?: string): void {
    const border: Border = cardBorder(label);
    const style: CellStyle = {
        font: label
            ? { color: { rgb: GRAY_TEXT } }
            : { size: 18, bold: true },
        fill: { type: 'pattern', patternType: 'solid', fgColor: { rgb: color } },
        alignment: { horizontal: 'center', vertical: 'center' },
        border
    };
    styleCells(sheet, addresses, style);
    if (numberFormat) {
        for (const address of addresses) {
            sheet.cell(address).numberFormat = numberFormat;
        }
    }
}

function columnWidthInPoints(widthChars: number): number {
    const widthPixels: number = Math.floor(((256 * widthChars + Math.floor(128 / 7)) / 256) * 7);
    return widthPixels * 0.75;
}

function addMonthlyChart(sheet: Worksheet, type: string, startRow: number, endRow: number, dataRange: string): Chart {
    const chartWidth: number = CHART_COLUMN_WIDTHS.reduce((width: number, columnWidth: number): number => {
        return width + columnWidthInPoints(columnWidth);
    }, 0);
    const chartHeight: number = (endRow - startRow - 2) * 15;
    return sheet.addChart(type, startRow, 1, chartWidth, chartHeight, dataRange);
}

function populateDataSheet(dataSheet: Worksheet): void {
    dataSheet.setColumnWidth(2, 23);
    dataSheet.setColumnWidth(3, 23);
    dataSheet.setColumnWidth(4, 10);
    dataSheet.setColumnWidth(5, 10);

    const headers: string[] = ['Months', 'Internet Sales Amount', 'Reseller Sales Amount', 'Unit Price', 'Customers'];
    for (let column: number = 1; column <= headers.length; column++) {
        dataSheet.cell(1, column).value = headers[column - 1];
    }

    for (let index: number = 0; index < MONTHS.length; index++) {
        const row: number = index + 2;
        dataSheet.cell(row, 1).value = MONTHS[index];
        dataSheet.cell(row, 2).number = INTERNET_SALES[index];
        dataSheet.cell(row, 3).number = RESELLER_SALES[index];
        dataSheet.cell(row, 4).number = UNIT_PRICES[index];
        dataSheet.cell(row, 5).number = CUSTOMERS[index];
    }

    dataSheet.cell('A14').value = 'Total';
    dataSheet.cell('B14').formula = '=SUM(B2:B13)';
    dataSheet.cell('C14').formula = '=SUM(C2:C13)';
    dataSheet.cell('D14').formula = '=AVERAGE(D2:D13)';
    dataSheet.cell('E14').formula = '=SUM(E2:E13)';

    dataSheet.cell('B17').value = '2018 Sales';
    dataSheet.cell('C17').number = 3845634;
    dataSheet.cell('B18').value = '2018 Sales';
    dataSheet.cell('C18').formula = '=B14+C14';
    dataSheet.cell('B19').value = 'Gain %';
    dataSheet.cell('C19').formula = '=(C18-C17)/10000000';
    dataSheet.cell('C19').numberFormat = '0.00%';
    dataSheet.cell('C17').numberFormat = '_($ #,##0.00';
    dataSheet.cell('C18').numberFormat = '_($ #,##0.00';

    for (let row: number = 2; row <= 14; row++) {
        for (let column: number = 2; column <= 4; column++) {
            dataSheet.cell(row, column).numberFormat = '_($ #,##0.00';
        }
    }
    const greenHeaderStyle: CellStyle = {
        font: { bold: true },
        fill: { type: 'pattern', patternType: 'solid', fgColor: { rgb: 'C6E0B4' } }
    };
    styleCells(dataSheet, ['A1', 'B1', 'C1', 'D1', 'E1'], greenHeaderStyle);
    styleCells(dataSheet, ['A14', 'B14', 'C14', 'D14', 'E14'], greenHeaderStyle);
}

function addDashboardCards(sheet: Worksheet): void {
    sheet.range('B14:C14').merge();
    sheet.range('B15:C15').merge();
    sheet.range('B17:C17').merge();
    sheet.range('B18:C18').merge();
    sheet.range('E14:F14').merge();
    sheet.range('E15:F15').merge();
    sheet.range('E17:F17').merge();
    sheet.range('E18:F18').merge();

    sheet.cell('B14').value = '$ 4.51 M';
    sheet.cell('E14').formula = '=Data!D14';
    sheet.cell('B17').formula = '=Data!C19';
    sheet.cell('E17').formula = '=Data!E14';
    sheet.cell('B15').value = 'Sales Amount';
    sheet.cell('E15').value = 'Average Unit Price';
    sheet.cell('B18').value = 'Gross Profit Margin';
    sheet.cell('E18').value = 'Customer Count';

    applyCardStyle(sheet, ['B14', 'C14'], KPI_COLORS[0], false, '$#,##0.00');
    applyCardStyle(sheet, ['E14', 'F14'], KPI_COLORS[1], false, '$#,##0.00');
    applyCardStyle(sheet, ['B17', 'C17'], KPI_COLORS[2], false, '0.00%');
    applyCardStyle(sheet, ['E17', 'F17'], KPI_COLORS[3], false, '#,###');
    applyCardStyle(sheet, ['B15', 'C15'], KPI_COLORS[0], true);
    applyCardStyle(sheet, ['E15', 'F15'], KPI_COLORS[1], true);
    applyCardStyle(sheet, ['B18', 'C18'], KPI_COLORS[2], true);
    applyCardStyle(sheet, ['E18', 'F18'], KPI_COLORS[3], true);
}

function createYearlySalesWorkbook(): Workbook {
    const workbook: Workbook = Workbook.create();
    const sheet: Worksheet = workbook.activeSheet;
    sheet.name = 'Sales Report';
    sheet.isGridLinesVisible = false;
    const dataSheet: Worksheet = workbook.addSheet('Data');

    for (let index: number = 0; index < CHART_COLUMN_WIDTHS.length; index++) {
        sheet.setColumnWidth(index + 1, CHART_COLUMN_WIDTHS[index]);
    }
    sheet.setRowHeight(1, 22.5);
    for (let row: number = 2; row <= 32; row++) {
        sheet.setRowHeight(row, 15);
    }
    sheet.setRowHeight(13, 12);
    sheet.setRowHeight(14, 21);
    sheet.setRowHeight(15, 15);
    sheet.setRowHeight(16, 3);
    sheet.setRowHeight(17, 21);
    sheet.setRowHeight(18, 15);
    sheet.setRowHeight(19, 12);

    sheet.range('A1:G1').merge();
    sheet.cell('A1').value = 'Yearly Sales';
    sheet.cell('A1').style = {
        font: { size: 14, bold: true },
        fill: { type: 'pattern', patternType: 'solid', fgColor: { rgb: KPI_COLORS[0] } },
        alignment: { horizontal: 'center', vertical: 'center' }
    };

    populateDataSheet(dataSheet);
    addDashboardCards(sheet);
    sheet.cell('G30').value = '.';

    const stackedColumnChart: Chart = addMonthlyChart(sheet, ChartType.ColumnStacked, 2, 13, 'Data!$A$1:$B$13');
    stackedColumnChart.isSeriesInRows = false;
    stackedColumnChart.chartTitle = 'Internet Sales Amount';
    stackedColumnChart.hasTitle = true;
    stackedColumnChart.chartTitleArea.bold = true;
    stackedColumnChart.chartTitleArea.size = 16;
    stackedColumnChart.hasLegend = true;
    stackedColumnChart.legend.position = LegendPosition.Bottom;
    stackedColumnChart.primaryValueAxis.numberFormat = '$#,###';
    stackedColumnChart.primaryValueAxis.hasMajorGridLines = false;
    stackedColumnChart.primaryCategoryAxis.hasMajorGridLines = false;
    stackedColumnChart.primaryCategoryAxis.majorTickMark = TickMarkType.None;
    stackedColumnChart.primaryCategoryAxis.minorTickMark = TickMarkType.None;
    stackedColumnChart.chartArea.fill.type = ChartFillType.Solid;
    stackedColumnChart.chartArea.fill.foreColor = 'FFFFFF';
    stackedColumnChart.chartArea.line.color = 'FFFFFF';
    stackedColumnChart.series[0].serieFormat.fill.type = ChartFillType.Solid;
    stackedColumnChart.series[0].serieFormat.fill.foreColor = '4472C4';
    stackedColumnChart.series[0].serieFormat.line.color = '4472C4';

    const comparisonChart: Chart = addMonthlyChart(sheet, ChartType.Line, 20, 32, 'Data!$A$1:$C$13');
    comparisonChart.isSeriesInRows = false;
    comparisonChart.chartTitle = 'Internet Sales vs Reseller Sales';
    comparisonChart.hasTitle = true;
    comparisonChart.chartTitleArea.bold = true;
    comparisonChart.chartTitleArea.size = 11;
    comparisonChart.chartTitleArea.color = '666666';
    comparisonChart.hasLegend = true;
    comparisonChart.legend.position = LegendPosition.Bottom;
    comparisonChart.legend.textArea.size = 9;
    comparisonChart.legend.textArea.color = '666666';
    comparisonChart.primaryValueAxis.numberFormat = '$#,###';
    comparisonChart.primaryValueAxis.hasMajorGridLines = false;
    comparisonChart.primaryCategoryAxis.hasMajorGridLines = false;
    comparisonChart.primaryCategoryAxis.majorTickMark = TickMarkType.None;
    comparisonChart.primaryCategoryAxis.minorTickMark = TickMarkType.None;
    comparisonChart.chartArea.fill.type = ChartFillType.Solid;
    comparisonChart.chartArea.fill.foreColor = 'FFFFFF';
    comparisonChart.chartArea.line.color = 'FFFFFF';
    const comparisonSeriesColors: string[] = ['4472C4', 'ED7D31'];
    for (let index: number = 0; index < comparisonChart.series.length; index++) {
        comparisonChart.series[index].serieFormat.line.color = comparisonSeriesColors[index];
    }

    return workbook;
}

function downloadWorkbook(bytes: Uint8Array): void {
    const blob: Blob = new Blob([bytes.slice().buffer as ArrayBuffer], {
        type: 'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet'
    });
    const link: HTMLAnchorElement = document.createElement('a');
    link.href = URL.createObjectURL(blob);
    link.download = 'YearlySales.xlsx';
    document.body.appendChild(link);
    link.click();
    document.body.removeChild(link);
    URL.revokeObjectURL(link.href);
}

(window as any).default = (): void => {
    loadCultureFiles();
    const button: Button = new Button();
    button.appendTo('#yearlysalesbtn');
    button.element.onclick = async (): Promise<void> => {
        const errorMessage: HTMLElement = document.getElementById('yearlysales-error') as HTMLElement;
        errorMessage.style.display = 'none';
        errorMessage.textContent = '';
        try {
            const bytes: Uint8Array = await createYearlySalesWorkbook().save();
            downloadWorkbook(bytes);
        } catch (error) {
            errorMessage.textContent = error instanceof Error ? error.message : 'Unable to generate the yearly sales workbook.';
            errorMessage.style.display = 'inline';
            console.error('Failed to generate the Yearly Sales workbook.', error);
        }
    };
};
