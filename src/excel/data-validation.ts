import { loadCultureFiles } from '../common/culture-loader';
import { Button } from '@syncfusion/ej2-buttons';
import { BorderStyle, Workbook } from '@syncfusion/ej2-xlsx';

(window as any).default = (): void => {
    loadCultureFiles();
    let button: Button = new Button();
    button.appendTo('#datavalidationbtn');
    button.element.onclick = (): void => {
        // Create a single worksheet containing all validation examples.
        let workbook: Workbook = Workbook.create();
        let sheet = workbook.activeSheet;

        // Title and validation table headings.
        sheet.range('B2:C2').merge();
        sheet.cell('B2').value = 'Simple Data validation';
        sheet.cell('B5').value = 'Validation criteria';
        sheet.cell('C5').value = 'Validation';
        sheet.cell('B2').style = {
            font: { bold: true, size: 16 },
            alignment: { horizontal: 'center' }
        };
        sheet.cell('B5').style = { font: { bold: true } };
        sheet.cell('C5').style = { font: { bold: true } };

        let validationCells: string[] = ['C7', 'C9', 'C11', 'C13', 'C15'];
        for (let cellAddress of validationCells) {
            sheet.cell(cellAddress).style = {
                border: {
                    left: { style: BorderStyle.Medium },
                    right: { style: BorderStyle.Medium },
                    top: { style: BorderStyle.Medium },
                    bottom: { style: BorderStyle.Medium }
                }
            };
        }

        // List validation.
        sheet.cell('B7').value = 'Select an item from the validation list';
        let listValidation = sheet.dataValidations.add('C7');
        listValidation.type = 'list';
        listValidation.firstFormula = '"Laptop,Mobile,TV"';
        listValidation.showListDropdown = true;
        listValidation.allowBlank = false;
        listValidation.showErrorMessage = true;
        listValidation.errorTitle = 'ERROR';
        listValidation.error = 'Select Laptob, Mobile, or TV from the dropdown list.';
        listValidation.promptTitle = 'Data Validation list';
        listValidation.prompt = 'Select an item from the validation list.';
        listValidation.showInputMessage = true;
 

        // Whole-number validation.
        sheet.cell('B9').value = 'Enter a Number to validate';
        let numberValidation = sheet.dataValidations.add('C9');
        numberValidation.type = 'whole';
        numberValidation.operator = 'between';
        numberValidation.firstFormula = '0';
        numberValidation.secondFormula = '10';
        numberValidation.showErrorMessage = true;
        numberValidation.errorTitle = 'ERROR';
        numberValidation.error = 'Enter Value between 0 to 10';
        numberValidation.prompt = 'Data Validation using Condition for Numbers';
        numberValidation.showInputMessage = true;

        // Date validation. Excel dates are stored as serial day numbers.
        sheet.cell('B11').value = 'Enter the Date to validate';
        let dateValidation = sheet.dataValidations.add('C11');
        dateValidation.type = 'date';
        dateValidation.operator = 'between';
        dateValidation.firstFormula = '37751';
        dateValidation.secondFormula = '38117';
        dateValidation.showErrorMessage = true;
        dateValidation.errorTitle = 'ERROR';
        dateValidation.error = 'Enter Value between 5/10/2003 to 5/10/2004';
        dateValidation.prompt = 'Data Validation using Condition for Date';
        dateValidation.showInputMessage = true;

        // Text-length validation.
        sheet.cell('B13').value = 'Enter the Text to validate';
        let textValidation = sheet.dataValidations.add('C13');
        textValidation.type = 'textLength';
        textValidation.operator = 'between';
        textValidation.firstFormula = '1';
        textValidation.secondFormula = '6';
        textValidation.showErrorMessage = true;
        textValidation.errorTitle = 'ERROR';
        textValidation.error = 'Retype text length to 6 character';
        textValidation.prompt = 'Data Validation using Condition for TextLength';
        textValidation.showInputMessage = true;

        // Time validation. Excel stores 10:00 and 12:00 as fractions of a day.
        sheet.cell('B15').value = 'Enter the Time to validate';
        let timeValidation = sheet.dataValidations.add('C15');
        timeValidation.type = 'time';
        timeValidation.operator = 'between';
        timeValidation.firstFormula = '0.4166666667';
        timeValidation.secondFormula = '0.5';
        timeValidation.showErrorMessage = true;
        timeValidation.errorTitle = 'ERROR';
        timeValidation.error = 'Enter the Correct time between 10 to 12';
        timeValidation.prompt = 'Data Validation using Condition for Time';
        timeValidation.showInputMessage = true;

        // Equivalent to UsedRange.AutofitColumns/AutofitRows for this fixed sample.
        sheet.setColumnWidth(2, 44);
        sheet.setColumnWidth(3, 20);
        for (let row: number = 2; row <= 15; row++) {
            sheet.setRowHeight(row, 22);
        }
        sheet.setRowHeight(2, 30);

        workbook.save().then((bytes: Uint8Array): void => {
            let blob: Blob = new Blob([bytes.slice().buffer as ArrayBuffer], {
                type: 'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet'
            });
            let a: HTMLAnchorElement = document.createElement('a');
            a.href = URL.createObjectURL(blob);
            a.download = 'DataValidation.xlsx';
            document.body.appendChild(a);
            a.click();
            document.body.removeChild(a);
            URL.revokeObjectURL(a.href);
        });
    };
};
