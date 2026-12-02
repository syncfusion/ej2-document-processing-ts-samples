import { loadCultureFiles } from '../common/culture-loader';
import { Button } from '@syncfusion/ej2-buttons';
import { WordDocument, ChartType, BuiltInStyle, Color, ParagraphAlignment } from '@syncfusion/ej2-docx';

async function generate(): Promise<void> {
    const doc = WordDocument.create();
    const section = doc.lastSection;
    section.pageSetup.margins.all = 70;
    let paragraph = section.body.paragraphs[0];
    paragraph.applyStyle(BuiltInStyle.Heading1);
    paragraph.paragraphFormat.horizontalAlignment = ParagraphAlignment.Center;
    paragraph.appendText('Northwind Management Report').characterFormat.textColor = Color.SteelBlue;
    paragraph = section.body.appendParagraph();
    paragraph.paragraphFormat.beforeSpacing = 20;
    const chart = paragraph.appendChart(ChartType.BarClustered, 490, 300);
    chart.chartTitle = 'Purchase Details';
    chart.chartTitleArea.fontName = 'Calibri';
    chart.chartTitleArea.size = 14;
    const data: any = [
        ['Gravad lax', 286, 1300], ['Louisiana Hot spiced Okara', 680, 700],
        ['Mascarpone Fabioli', 288, 1280], ['Wimmers gute SemmelKnodel', 200, 1200],
        ['Maxilaku', 731, 2660]
    ];
    chart.chartData.setValue(1, 1, '');
    chart.chartData.setValue(1, 2, 'Sum of Purchases');
    chart.chartData.setValue(1, 3, 'Sum of Future Expenses');
    data.forEach((row: any, i: any) => {
        chart.chartData.setValue(i + 2, 1, row[0]);
        chart.chartData.setValue(i + 2, 2, row[1]);
        chart.chartData.setValue(i + 2, 3, row[2]);
    });
    const purchaseSeries = chart.addSeries('Sum of Purchases');
    purchaseSeries.categoryLabels = chart.chartData.getRange(2, 1, 6, 1);
    purchaseSeries.values = chart.chartData.getRange(2, 2, 6, 2);
    const expenseSeries = chart.addSeries('Sum of Future Expenses');
    expenseSeries.categoryLabels = chart.chartData.getRange(2, 1, 6, 1);
    expenseSeries.values = chart.chartData.getRange(2, 3, 6, 3);
    chart.hasDataTable = true;
    chart.hasLegend = false;
    chart.chartArea.fill.foreColor = '#D0CECE';
    chart.plotArea.fill.foreColor = '#D0CECE';
    doc.save('BarChart.docx');
}

(window as any).default = (): void => {
    loadCultureFiles();
    const button: Button = new Button();
    button.appendTo('#wordBarChartBtn');
    button.element.onclick = (): void => {
        generate()
            .catch((err: Error) => { console.error('Generate DOCX failed:', err); });
    };
};
