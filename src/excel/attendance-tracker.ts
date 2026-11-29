import { loadCultureFiles } from '../common/culture-loader';
import { Button } from '@syncfusion/ej2-buttons';
import { BorderStyle, Workbook } from '@syncfusion/ej2-xlsx';
import type { Border, ConditionalFormat } from '@syncfusion/ej2-xlsx';

const EMPLOYEE_NAMES: string[] = [
    'Maria Anders', 'Ana Trujillo', 'Antonio Moreno', 'Thomas Hardy', 'Christina Berglund',
    'Hanna Moos', 'Frederique Citeaux', 'Martin Sommer', 'Laurence Lebihan', 'Elizabeth Lincoln',
    'Victoria Ashworth', 'Patricio Simpson', 'Francisco Chang', 'Yang Wang', 'Pedro Afonso',
    'Elizabeth Brown', 'Steve Rogers', 'Ann Devon', 'Philip Cramer', 'Daniel Tonini',
    'Annette Roulet', 'John Smith', 'Maria Larsson', 'Howard Stark', 'Peter Franken',
    'Aria Cruz', 'Philip Gary', 'Fran Willamson', 'Howard Snyde', 'Mario Pontes'
];
const SUPERVISORS: string[] = ['Mary Saveley', 'Liz Nixon', 'Liu Wong', 'Michael Holz'];
const DAY_STATUSES: string[] = ['P', 'L', 'P', 'A', 'P'];
const REPORT_YEAR: number = 2019;
const REPORT_MONTH: number = 0;
const LAST_DAY_COLUMN: number = 38;
type BorderEdge = Border['left'];

function borderEdge(color: string): BorderEdge {
    return { style: BorderStyle.Medium, color: { rgb: color } };
}

function cellBorder(color: string): Border {
    const edge: BorderEdge = borderEdge(color);
    return { left: edge, right: edge, top: edge, bottom: edge };
}

function columnName(column: number): string {
    let name: string = '';
    while (column > 0) {
        const remainder: number = (column - 1) % 26;
        name = String.fromCharCode(65 + remainder) + name;
        column = Math.floor((column - 1) / 26);
    }
    return name;
}

function downloadWorkbook(bytes: Uint8Array): void {
    const blob: Blob = new Blob([bytes.slice().buffer as ArrayBuffer], {
        type: 'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet'
    });
    const link: HTMLAnchorElement = document.createElement('a');
    link.href = URL.createObjectURL(blob);
    link.download = 'AttendanceTracker.xlsx';
    document.body.appendChild(link);
    link.click();
    document.body.removeChild(link);
    URL.revokeObjectURL(link.href);
}

function addStatusRule(sheet: ReturnType<Workbook['sheet']>, status: string, color: string): void {
    const rule: ConditionalFormat = sheet.conditionalFormats.add('H2:AL31');
    rule.type = 'cellIs';
    rule.operator = 'equal';
    rule.firstFormula = `"${status}"`;
    rule.format = {
        fill: { type: 'pattern', patternType: 'solid', bgColor: { rgb: color } }
    };
}

function addDataBar(sheet: ReturnType<Workbook['sheet']>, address: string, color: string): void {
    const rule: ConditionalFormat = sheet.conditionalFormats.add(address);
    rule.type = 'dataBar';
    if (rule.dataBar) {
        rule.dataBar.minPoint = { type: 'lowestValue' };
        rule.dataBar.maxPoint = { type: 'highestValue' };
        rule.dataBar.barColor = { rgb: color };
    }
}

function createAttendanceWorkbook(): Workbook {
    const workbook: Workbook = Workbook.create();
    const sheet = workbook.activeSheet;
    const now: Date = new Date();
    sheet.name = `${now.toLocaleString('en-US', { month: 'short' })}-${now.getFullYear()}`;

    for (let column: number = 1; column <= LAST_DAY_COLUMN; column++) {
        sheet.setColumnWidth(column, column <= 2 ? 20 : column <= 7 ? 16 : 4);
    }
    for (let row: number = 1; row <= 31; row++) {
        sheet.setRowHeight(row, row === 1 ? 24 : 20);
    }

    const headers: string[] = [
        'Employee Name', 'Supervisor', 'Present Count', 'Leave Count',
        'Absent Count', 'Unplanned %', 'Planned %'
    ];
    for (let column: number = 1; column <= LAST_DAY_COLUMN; column++) {
        const cell = sheet.cell(1, column);
        const isMetadataColumn: boolean = column <= headers.length;
        if (isMetadataColumn) {
            cell.value = headers[column - 1];
        } else if (column === 8) {
            cell.dateTime = new Date(REPORT_YEAR, REPORT_MONTH, 1);
        } else {
            const previousColumn: string = columnName(column - 1);
            cell.formula = `=${previousColumn}1+1`;
        }
        cell.style = {
            font: { bold: true, size: 12, color: { rgb: 'FFFFFF' } },
            fill: { type: 'pattern', patternType: 'solid', fgColor: { rgb: '3A3838' } },
            border: cellBorder('D3D3D3'),
            alignment: {
                horizontal: column <= 2 ? 'left' : column <= 7 ? 'left' : 'center',
                vertical: 'center',
                indent: column <= 7 ? 1 : 0
            }
        };
        if (column >= 8) {
            cell.numberFormat = 'd';
        }
    }

    const randomItem = (items: string[]): string => items[Math.floor(Math.random() * items.length)];
    for (let employeeIndex: number = 0; employeeIndex < EMPLOYEE_NAMES.length; employeeIndex++) {
        const row: number = employeeIndex + 2;
        sheet.cell(row, 1).value = EMPLOYEE_NAMES[employeeIndex];
        sheet.cell(row, 2).value = randomItem(SUPERVISORS);
        for (let day: number = 1; day <= 31; day++) {
            const date: Date = new Date(REPORT_YEAR, REPORT_MONTH, day);
            const status: string = date.getDay() === 0 || date.getDay() === 6 ? 'WE' : randomItem(DAY_STATUSES);
            sheet.cell(row, day + 7).value = status;
        }

        sheet.cell(row, 3).formula = `=COUNTIF(H${row}:AL${row},"P")`;
        sheet.cell(row, 4).formula = `=COUNTIF(H${row}:AL${row},"L")`;
        sheet.cell(row, 5).formula = `=COUNTIF(H${row}:AL${row},"A")`;
        sheet.cell(row, 6).formula = `=E${row}/(C${row}+D${row}+E${row})`;
        sheet.cell(row, 7).formula = `=D${row}/(C${row}+D${row}+E${row})`;
        for (let column: number = 1; column <= LAST_DAY_COLUMN; column++) {
            sheet.cell(row, column).style = {
                font: { bold: true, size: 12, color: { rgb: '404040' } },
                border: column <= 7 ? cellBorder('D3D3D3') : cellBorder('FFFFFF'),
                alignment: {
                    horizontal: column <= 2 ? 'left' : 'center',
                    vertical: 'center',
                    indent: column <= 2 ? 1 : 0
                }
            };
        }
        sheet.cell(row, 6).numberFormat = '.00 %';
        sheet.cell(row, 7).numberFormat = '.00 %';
    }

    const attendanceValidation = sheet.dataValidations.add('H2:AL31');
    attendanceValidation.type = 'list';
    attendanceValidation.listValues = ['P', 'A', 'L', 'WE'];

    addStatusRule(sheet, 'L', 'FDA75C');
    addStatusRule(sheet, 'A', 'FF697C');
    addStatusRule(sheet, 'P', '43E979');
    addStatusRule(sheet, 'WE', 'F0F0F0');

    addDataBar(sheet, 'C2:C31', '3DF28E');
    addDataBar(sheet, 'D2:D31', 'F24717');
    addDataBar(sheet, 'E2:E31', 'FF0A45');
    addDataBar(sheet, 'F2:F31', '8E8E8E');
    addDataBar(sheet, 'G2:G31', '3888FE');
    return workbook;
}

(window as any).default = (): void => {
    loadCultureFiles();
    const button: Button = new Button();
    button.appendTo('#attendancetrackerbtn');
    button.element.onclick = async (): Promise<void> => {
        const errorMessage: HTMLElement = document.getElementById('attendancetracker-error') as HTMLElement;
        errorMessage.style.display = 'none';
        errorMessage.textContent = '';
        try {
            const bytes: Uint8Array = await createAttendanceWorkbook().save();
            downloadWorkbook(bytes);
        } catch (error) {
            errorMessage.textContent = error instanceof Error ? error.message : 'Unable to generate the attendance workbook.';
            errorMessage.style.display = 'inline';
            console.error('Failed to generate the Attendance Tracker workbook.', error);
        }
    };
};
