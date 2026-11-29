import { loadCultureFiles } from '../common/culture-loader';
import { Button } from '@syncfusion/ej2-buttons';
import { DataLabelPosition, TickMarkType, ChartType, ChartFillType, LegendPosition, Workbook } from '@syncfusion/ej2-xlsx';

(window as any).default = (): void => {
    loadCultureFiles();
    let button: Button = new Button();
    button.appendTo('#columnchartbtn');
    button.element.onclick = (): void => {
        // Create a new workbook
        let workbook: Workbook = Workbook.create();
        let sheet = workbook.activeSheet;
        // Write and format the sales report data into the worksheet
        sheet.range('A1:C1').merge();
        sheet.cell('A1').value = 'Sales Report';
        sheet.cell('A2').value = 'Items';
        sheet.cell('B2').value = 'Amount (in $)';
        sheet.cell('C2').value = 'Count';
        let items: string[] = ['Beverages', 'Condiments', 'Confections', 'Dairy Products', 'Grains/Cereals'];
        let amounts: number[] = [2776, 1077, 2287, 1368, 3325];
        let counts: number[] = [925, 378, 880, 581, 189];
        for (let i: number = 0; i < items.length; i++) {
            sheet.cell(3 + i, 1).value = items[i];
            sheet.cell(3 + i, 2).number = amounts[i];
            sheet.cell(3 + i, 3).number = counts[i];
            sheet.cell(3 + i, 2).numberFormat = '$#,##0';
            sheet.cell(3 + i, 3).numberFormat = '#,##0';
        }
        // Content-sized widths for A:C (the XLSX API has no auto-fit operation).
        sheet.setColumnWidth(1, 24);
        sheet.setColumnWidth(2, 18);
        sheet.setColumnWidth(3, 14);
        sheet.setRowHeight(1, 32);
        sheet.setRowHeight(2, 24);
        let cellBorder = {
            left: { style: 'thin' as const, color: { rgb: 'E6E6E6' } },
            right: { style: 'thin' as const, color: { rgb: 'E6E6E6' } },
            top: { style: 'thin' as const, color: { rgb: 'E6E6E6' } },
            bottom: { style: 'thin' as const, color: { rgb: 'E6E6E6' } }
        };
        sheet.cell('A1').style = {
            font: { name: 'Verdana', bold: true, size: 24, color: { rgb: 'FFFFFF' } },
            fill: { type: 'pattern', patternType: 'solid', fgColor: { rgb: '1F4E78' } },
            alignment: { horizontal: 'center', vertical: 'center' },
            border: cellBorder
        };
        for (let col: number = 1; col <= 3; col++) {
            sheet.cell(2, col).style = {
                font: { name: 'Verdana', bold: true, size: 12, color: { rgb: '000000' } },
                fill: { type: 'pattern', patternType: 'solid', fgColor: { rgb: 'F5F5F5' } },
                alignment: { horizontal: col === 1 ? 'left' : 'right', vertical: 'center' },
                border: cellBorder
            };
            for (let row: number = 3; row <= 7; row++) {
                sheet.cell(row, col).style = {
                    font: { name: 'Verdana', size: 11, color: { rgb: '000000' } },
                    fill: {
                        type: 'pattern',
                        patternType: 'solid',
                        fgColor: { rgb: '9BC2E6' }
                    },
                    alignment: { horizontal: col === 1 ? 'left' : 'right', vertical: 'center' },
                    border: cellBorder
                };
            }
        }
        // Re-apply number formats after style (style assignment can drop them)
        for (let row: number = 3; row <= 7; row++) {
            sheet.cell(row, 2).numberFormat = '$#,##0';
            sheet.cell(row, 3).numberFormat = '#,##0';
        }
        // Add a clustered column chart below the data using both numeric columns
        let chart = sheet.addChart(
            ChartType.ColumnClustered,
            10, 1, 560, 340,
            'Sheet1!$A$2:$C$7'
        );
        chart.chartTitle = 'Sales Report';
        chart.hasTitle = true;
        chart.hasLegend = true;
        chart.legend.position = LegendPosition.Bottom;
        chart.chartTitleArea.size = 16;
        chart.chartTitleArea.bold = true;
        chart.chartArea.fill.type = ChartFillType.Solid;
        chart.chartArea.fill.foreColor = 'FFFFFF';
        chart.plotArea.fill.type = ChartFillType.Solid;
        chart.plotArea.fill.foreColor = 'F7FBFF';
        chart.plotArea.line.color = 'B4C7E7';
        chart.plotArea.line.weightPt = 1;

        // Category (X) axis: draw it and title it 'Items'
        let categoryAxis = chart.primaryCategoryAxis;
        categoryAxis.visible = true;
        categoryAxis.title = 'Items';
        categoryAxis.titleArea.bold = true;
        categoryAxis.titleArea.size = 12;
        categoryAxis.hasMajorGridLines = false;
        categoryAxis.majorTickMark = TickMarkType.Outside;
        categoryAxis.minorTickMark = TickMarkType.None;

        // Value (Y) axis: draw it, title it 'Amount / Count', and grid the
        // plot against it
        let valueAxis = chart.primaryValueAxis;
        valueAxis.visible = true;
        valueAxis.title = 'Amount / Count';
        valueAxis.titleArea.bold = true;
        valueAxis.titleArea.size = 12;
        valueAxis.hasMajorGridLines = true;
        valueAxis.majorTickMark = TickMarkType.Outside;
        valueAxis.minorTickMark = TickMarkType.None;
        valueAxis.numberFormat = '#,##0';

        // Data labels and distinct colors for both numeric series
        let seriesColors: string[] = ['4472C4', 'ED7D31'];
        for (let i: number = 0; i < chart.series.length; i++) {
            let series = chart.series[i];
            series.dataLabels.isValue = true;
            series.dataLabels.position = DataLabelPosition.OutsideEnd;
            series.dataLabels.textArea.size = 8;
            series.dataLabels.textArea.bold = false;
            series.serieFormat.fill.type = ChartFillType.Solid;
            series.serieFormat.fill.foreColor = seriesColors[i] || '4472C4';
            series.serieFormat.line.color = seriesColors[i] || '4472C4';
        }

        // Save and download the XLSX
        workbook.save().then((bytes: Uint8Array) => {
            let blob: Blob = new Blob([bytes.slice().buffer as ArrayBuffer], { type: 'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet' });
            let a: HTMLAnchorElement = document.createElement('a');
            a.href = URL.createObjectURL(blob);
            a.download = 'ColumnChart.xlsx';
            document.body.appendChild(a);
            a.click();
            document.body.removeChild(a);
            URL.revokeObjectURL(a.href);
        });
    }
};
