import { loadCultureFiles } from '../common/culture-loader';
import { Button } from '@syncfusion/ej2-buttons';
import { Color, BorderStyle, WordDocument, BuiltinTableStyle, ConditionalFormattingType } from '@syncfusion/ej2-docx';

(window as any).default = (): void => {
    loadCultureFiles();
    let button: Button = new Button();
    button.appendTo('#createbtn');
    button.element.onclick = (): void => {
        let doc = WordDocument.create();
		let section = doc.sections[0];
        let table = section.body.appendTable();
        table.resetCells(11, 6);

        let data: string[][] = [
            ['Supplier ID', 'Company Name', 'Contact Name', 'Address', 'City', 'Country'],
            ['1', 'Exotic Liquids', 'Charlotte Cooper', '49 Gilbert St.', 'London', 'UK'],
            ['2', 'New Orleans Cajun Delights', 'Shelley Burke', 'P.O. Box 78934', 'New Orleans', 'USA'],
            ['3', "Grandma Kelly's Homestead", 'Regina Murphy', '707 Oxford Rd.', 'Ann Arbor', 'USA'],
            ['4', 'Tokyo Traders', 'Yoshi Nagase', '9-8 Sekimai Musashino-shi', 'Tokyo', 'Japan'],
            ['5', "Cooperativa de Quesos 'Las Cabras'", 'Antonio del Valle Saavedra', 'Calle del Rosal 4', 'Oviedo', 'Spain'],
            ['6', "Mayumi's", 'Mayumi Ohno', '92 Setsuko Chuo-ku', 'Osaka', 'Japan'],
            ['7', 'Pavlova, Ltd.', 'Ian Devling', '74 Rose St. Moonie Ponds', 'Melbourne', 'Australia'],
            ['8', 'Specialty Biscuits, Ltd.', 'Peter Wilson', "29 King's Way", 'Manchester', 'UK'],
            ['9', 'PB Knäckebröd AB', 'Lars Peterson', 'Kaloadagatan 13', 'Göteborg', 'Sweden'],
            ['10', 'Refrescos Americanas LTDA', 'Carlos Diaz', 'Av. das Americanas 12.890', 'São Paulo', 'Brazil']
        ];
        for (let row: number = 0; row < data.length; row++) {
            for (let col: number = 0; col < data[row].length; col++) {
                table.rows[row].cells[col].appendParagraph().appendText(data[row][col]);
            }
        }

        let builtInStyle = document.getElementById('Radio1') as HTMLInputElement;
        if (builtInStyle && builtInStyle.checked) {
            table.applyStyle(BuiltinTableStyle.LightShading);
        } else {
            let borderColor = Color.Black;
            let tableStyle = doc.addTableStyle('Tablestyle');
            tableStyle.tableProperties.rowStripe = 1;
            tableStyle.tableProperties.columnStripe = 1;
            tableStyle.tableProperties.leftIndent = 0;

            tableStyle.tableProperties.paddings.top = 0;
            tableStyle.tableProperties.paddings.bottom = 0;
            tableStyle.tableProperties.paddings.left = 5.4;
            tableStyle.tableProperties.paddings.right = 5.4;

            let borders = tableStyle.tableProperties.borders;
            borders.top.borderType = BorderStyle.Single;
            borders.top.lineWidth = 1;
            borders.top.color = Color.AliceBlue;

            let otherBorders = [borders.bottom, borders.left, borders.right, borders.horizontal];
            for (let i: number = 0; i < otherBorders.length; i++) {
                otherBorders[i].borderType = BorderStyle.Single;
                otherBorders[i].lineWidth = 1;
                otherBorders[i].color = borderColor;
            }
            borders.space = 0;

            // Applies conditional formatting for first row
            let firstRowStyle = tableStyle.conditionalFormattingStyles.add(ConditionalFormattingType.FirstRow);
            firstRowStyle.characterFormat.bold = true;
            firstRowStyle.characterFormat.textColor = Color.White;
            firstRowStyle.cellProperties.backgroundColor = Color.Blue;

            // Applies conditional formatting for first column
            let firstColumnStyle = tableStyle.conditionalFormattingStyles.add(ConditionalFormattingType.FirstColumn);
            firstColumnStyle.characterFormat.bold = true;

            // Applies conditional formatting for odd row
            let oddRowBandingStyle = tableStyle.conditionalFormattingStyles.add(ConditionalFormattingType.OddRowBand);
            oddRowBandingStyle.cellProperties.backgroundColor = Color.WhiteSmoke;

            table.applyStyle('Tablestyle');
        }

        let bytes: Uint8Array = doc.saveSync();
        let copy: Uint8Array = new Uint8Array(bytes.byteLength);
        copy.set(bytes);
        let blob: Blob = new Blob([copy.buffer as ArrayBuffer], {
            type: 'application/vnd.openxmlformats-officedocument.wordprocessingml.document'
        });
        let url: string = URL.createObjectURL(blob);
        let anchor: HTMLAnchorElement = document.createElement('a');
        anchor.href = url;
        anchor.download = 'TableStyles.docx';
        document.body.appendChild(anchor);
        anchor.click();
        document.body.removeChild(anchor);
        URL.revokeObjectURL(url);
    };
};
