import { loadCultureFiles } from '../common/culture-loader';
import { Button } from '@syncfusion/ej2-buttons';
import { Workbook } from '@syncfusion/ej2-xlsx';

function createFormulaWorkbook(): Workbook {
    const workbook: Workbook = Workbook.create();
    const sheet = workbook.activeSheet;

    for (let row: number = 1; row <= 15; row++) {
        for (let column: number = 1; column <= 5; column++) {
            sheet.cell(row, column).style = { font: { name: 'Tahoma' } };
        }
    }

    sheet.range('B1:E1').merge();
    sheet.cell('B1').text = 'Excel formula support';
    sheet.cell('B1').style = { font: { name: 'Tahoma', bold: true, size: 14 } };

    sheet.cell('A2').text = 'Array formulas';
    sheet.cell('A2').style = { font: { name: 'Tahoma', bold: true, size: 14 } };
    [10, 20, 30, 40].forEach((value: number, index: number): void => {
        sheet.cell(2, index + 2).number = value;
        sheet.cell(3, index + 2).formula = `${String.fromCharCode(66 + index)}2+100`;
    });

    sheet.cell('A5').text = 'Formula';
    sheet.cell('B5').text = 'Result';
    sheet.cell('A5').style = { font: { name: 'Tahoma', bold: true, size: 14 } };
    sheet.cell('B5').style = { font: { name: 'Tahoma', bold: true, size: 14 } };

    sheet.cell('A7').text = 'ABS(ABS(-B3))';
    sheet.cell('B7').formula = 'ABS(ABS(-B3))';
    sheet.cell('C7').number = 10;

    sheet.cell('A9').text = 'SUM(B3,C3)';
    sheet.cell('B9').formula = 'SUM(B3,C3)';
    sheet.cell('C9').number = 10;

    sheet.cell('A11').text = 'MIN({10,20,30;5,15,35;6,16,36})';
    sheet.cell('B11').formula = 'MIN({10,20,30;5,15,35;6,16,36})';

    sheet.cell('A13').text = 'LOOKUP(B3,B3:E8)';
    sheet.cell('B13').formula = 'LOOKUP(B3,B3:E3)';

    sheet.cell('A15').text = 'C7+C9';
    sheet.cell('B15').formula = 'C7+C9';

    sheet.setColumnWidth(1, 45);
    return workbook;
}

(window as any).default = (): void => {
    loadCultureFiles();

    const readButton: Button = new Button();
    readButton.appendTo('#readformula');
    readButton.element.onclick = (): void => {
        const workbook: Workbook = Workbook.create();
        const sheet = workbook.activeSheet;
        const firstValue: number = 10;
        const secondValue: number = 10;
        sheet.cell('A1').number = firstValue;
        sheet.cell('B1').number = secondValue;
        sheet.cell('C1').formula = 'A1+B1';

        const computedValue: HTMLElement | null = document.getElementById('computedvalue');
        const formulaString: HTMLElement | null = document.getElementById('formulastring');
        if (computedValue) {
            computedValue.textContent = String(firstValue + secondValue);
        }
        if (formulaString) {
            formulaString.textContent = `=${sheet.cell('C1').formula ?? ''}`;
        }
    };

    const writeButton: Button = new Button();
    writeButton.appendTo('#writeformula');
    writeButton.element.onclick = async (): Promise<void> => {
        const status: HTMLElement | null = document.getElementById('formulaStatus');
        writeButton.disabled = true;
        try {
            const workbook: Workbook = createFormulaWorkbook();
            const bytes: Uint8Array = await workbook.save();
            const blob: Blob = new Blob([bytes.slice().buffer as ArrayBuffer], {
                type: 'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet'
            });
            const link: HTMLAnchorElement = document.createElement('a');
            link.href = URL.createObjectURL(blob);
            link.download = 'Formulas.xlsx';
            document.body.appendChild(link);
            link.click();
            document.body.removeChild(link);
            URL.revokeObjectURL(link.href);
        } catch (error) {
            if (status) {
                status.textContent = error instanceof Error ? error.message : 'Unable to generate the workbook.';
            }
        } finally {
            writeButton.disabled = false;
        }
    };
};