import { loadCultureFiles } from '../common/culture-loader';
import { Button } from '@syncfusion/ej2-buttons';
import { CharacterFormat, Color, HorizontalAlignment, ParagraphAlignment, HorizontalOrigin, VerticalOrigin, AutoShapeType, WordDocument } from '@syncfusion/ej2-docx';

(window as any).default = (): void => {
    loadCultureFiles();
    let button: Button = new Button();
    button.appendTo('#wordShapeBtn');
    button.element.onclick = (): void => {
        let doc = WordDocument.create();

        // Adds a rounded rectangle shape with the given label and fill color
        const addProcessShape = (verticalPosition: number, text: string, fillColor: Color): void => {
            let shape = doc.lastParagraph.appendShape(AutoShapeType.RoundedRectangle, 130, 45);
            shape.horizontalAlignment = HorizontalAlignment.Center;
            shape.horizontalOrigin = HorizontalOrigin.Page;
            shape.verticalOrigin = VerticalOrigin.Page;
            shape.verticalPosition = verticalPosition;
            // Set AllowOverlap to true for overlapping shapes
            shape.wrapFormat.allowOverlap = true;
            shape.fillFormat.color = fillColor;
            // Add text body contents to the shape
            let para = shape.textBody.appendParagraph();
            para.paragraphFormat.horizontalAlignment = ParagraphAlignment.Center;
            let format = new CharacterFormat(para);
            format.assign({ bold: true, textColor: Color.White, fontSize: 12, fontName: 'Verdana' });
            para.appendText(text).applyCharacterFormat(format);
        };

        // Adds a down arrow shape between the process shapes
        const addArrowShape = (verticalPosition: number): void => {
            let shape = doc.lastParagraph.appendShape(AutoShapeType.DownArrow, 45, 45);
            shape.horizontalAlignment = HorizontalAlignment.Center;
            shape.horizontalOrigin = HorizontalOrigin.Page;
            shape.verticalOrigin = VerticalOrigin.Page;
            shape.verticalPosition = verticalPosition;
            shape.wrapFormat.allowOverlap = true;
        };

        addProcessShape(50, 'Requirement', Color.Blue);
        addArrowShape(95);
        addProcessShape(140, 'Design', Color.Orange);
        addArrowShape(185);
        addProcessShape(230, 'Execution', Color.Blue);
        addArrowShape(275);
        addProcessShape(320, 'Testing', Color.Violet);
        addArrowShape(365);
        addProcessShape(410, 'Release', Color.PaleVioletRed);

        doc.save('Shapes.docx');
    };
};
