import { loadCultureFiles } from '../common/culture-loader';
import { Button } from '@syncfusion/ej2-buttons';
import { Workbook } from '@syncfusion/ej2-xlsx';

(window as any).default = (): void => {
    loadCultureFiles();
    let button: Button = new Button();
    button.appendTo('#protectbtn');
    button.element.onclick = (): void => {
        // Which protection level the user selected: 'sheet' or 'workbook'
        let selected: HTMLInputElement = document.querySelector('input[name="protectionType"]:checked');
        let protectionType: string = selected ? selected.value : 'sheet';

        // The password used to protect the sheet or workbook. Anyone who wants
        // to unprotect it in Excel (Review > Unprotect Sheet / Protect
        // Workbook) must enter this password.
        let password: string = 'syncfusion';

        if (protectionType === 'workbook') {
            generateWorkbookProtection(password);
        } else {
            generateSheetProtection(password);
        }
    };

    /** Build a workbook whose structure is protected (sheets cannot be added, deleted, renamed, or moved). */
    function generateWorkbookProtection(password: string): void {
        // Create a new workbook with the default 'Sheet1'
        let workbook: Workbook = Workbook.create();
        let sheet = workbook.activeSheet;

        // Explain what protection means for this file
        sheet.cell('A1').value = 'Protected Workbook';
        sheet.cell('A1').style = { font: { bold: true, size: 14 } };
        sheet.cell('A3').value = 'This workbook\'s structure is protected with the password "' + password + '".';
        sheet.cell('A4').value = 'Sheets cannot be inserted, deleted, renamed, hidden, or moved.';
        sheet.cell('A5').value = 'To unprotect it in Excel: Review > Protect Workbook, then enter the password.';
        sheet.cell('A7').value = 'Cell contents stay editable - only the workbook structure is locked.';

        // Protect the workbook (structure and windows) with the password. This
        // is Excel's "Protect Workbook" behavior: it does not encrypt the file
        // and does not lock cells.
        workbook.protect(password, { lockStructure: true, lockWindows: true });

        // Column widths for readability
        sheet.setColumnWidth(1, 72);

        saveWorkbook(workbook, 'WorkbookProtection.xlsx');
    }

    /** Build a workbook whose active sheet is protected (locked cells reject edits). */
    function generateSheetProtection(password: string): void {
        // Create a new workbook and access the first worksheet
        let workbook: Workbook = Workbook.create();
        let sheet = workbook.activeSheet;

        // Write the content of the protected sheet
        sheet.cell('A1').value = 'Protected Sheet';
        sheet.cell('A1').style = { font: { bold: true, size: 14 } };
        sheet.cell('A3').value = 'This worksheet is protected with the password "' + password + '".';
        sheet.cell('A4').value = 'To unprotect it in Excel: Review > Unprotect Sheet, then enter the password.';
        sheet.cell('A6').value = 'Locked cell (cannot be edited while protection is on)';
        sheet.cell('A6').style = { protection: { locked: true } };

        // By default every cell is locked. Keep B7 blank but unlock it so the
        // user can still enter a value while the rest of the sheet is protected.
        sheet.cell('A7').value = 'Unlocked cell (open for input while protection is on)';
        sheet.cell('B7').style = { protection: { locked: false } };

        // Protect the sheet with the password. The option flags define what the
        // user may still do while the sheet is protected: here selecting locked
        // and unlocked cells stays allowed, and formatting cells stays allowed.
        sheet.protect(password, {
            allowsSelectLockedCells: true,
            allowsSelectUnlockedCells: true,
            allowsFormatCells: true
        });

        // Column widths for readability
        sheet.setColumnWidth(1, 55);
        sheet.setColumnWidth(2, 16);

        saveWorkbook(workbook, 'SheetProtection.xlsx');
    }

    /** Save the workbook bytes and download the workbook as an XLSX file. */
    function saveWorkbook(workbook: Workbook, fileName: string): void {
        workbook.save().then((bytes: Uint8Array): void => {
            let blob: Blob = new Blob([bytes.slice().buffer as ArrayBuffer], {
                type: 'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet'
            });
            let a: HTMLAnchorElement = document.createElement('a');
            a.href = URL.createObjectURL(blob);
            a.download = fileName;
            document.body.appendChild(a);
            a.click();
            document.body.removeChild(a);
            URL.revokeObjectURL(a.href);
        });
    }
};
