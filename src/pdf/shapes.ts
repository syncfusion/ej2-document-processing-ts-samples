import { loadCultureFiles } from '../common/culture-loader';
import { Button } from '@syncfusion/ej2-buttons';
import { PdfDocument, PdfPage, PdfGraphics, PdfStandardFont, PdfBrush, PdfPen, PdfFontFamily, PdfFontStyle, PdfLineJoin, PdfShapeElement, PdfShapeType, PdfLayoutFormat, PdfLayoutType, PdfLayoutBreakType } from '@syncfusion/ej2-pdf';
(window as any).default = (): void => {
    loadCultureFiles();
    // Draw the shapes document when the button is clicked.
    const button: Button = new Button({}, '#shapebtn');
    button.element.onclick = (): void => {
        const doc: PdfDocument = new PdfDocument();
        const page: PdfPage = doc.addPage();
        const g: PdfGraphics = page.graphics;
        const headerFont: PdfStandardFont = new PdfStandardFont(PdfFontFamily.helvetica, 14, PdfFontStyle.bold);
        const darkBlueBrush: PdfBrush = new PdfBrush({ r: 0, g: 0, b: 139 });
        const greenBrush: PdfBrush = new PdfBrush({ r: 0, g: 128, b: 0 });
        const brownBrush: PdfBrush = new PdfBrush({ r: 165, g: 42, b: 42 });
        // Brown rounded pen used by the polygon and pie sections.
        const brownPen: PdfPen = new PdfPen({ r: 165, g: 42, b: 42 }, 10, { lineJoin: PdfLineJoin.round });
        const pointNum: number = 16;
        const radius: number = 100;
        const center: { x: number, y: number } = { x: 140, y: 140 };
        // Build the points of a regular 16-sided polygon.
        const polygonPoints: Array<{ x: number, y: number }> = makeRegularPolygon(center.x, center.y, radius, pointNum);
        // Draw a polygon with brown stroke and green fill.
        g.drawString('Polygon', headerFont, { x: 50, y: 0, width: 100, height: 100 }, darkBlueBrush);
        g.drawPolygon(polygonPoints, brownPen, greenBrush);
        // Draw three pie slices forming a circle.
        const pieBounds: { x: number, y: number, width: number, height: number } = { x: 20, y: 280, width: 200, height: 200 };
        g.drawString('Pie shape', headerFont, { x: 50, y: 250, width: 100, height: 100 }, darkBlueBrush);
        g.drawPie(pieBounds, 180, 60, brownPen, greenBrush);
        g.drawPie(pieBounds, 360 - 60, 60, brownPen, greenBrush);
        g.drawPie(pieBounds, 60, 60, brownPen, greenBrush);
        // Draw four arcs forming a circle with alternating colors.
        g.drawString('Arcs', headerFont, { x: 330, y: 0, width: 100, height: 100 }, darkBlueBrush);
        const arcBounds: { x: number, y: number, width: number, height: number } = { x: 310, y: 40, width: 200, height: 200 };
        g.drawArc(arcBounds, 0, 90, new PdfPen({ r: 165, g: 42, b: 42 }, 11));
        g.drawArc({ x: arcBounds.x - 10, y: arcBounds.y, width: arcBounds.width, height: arcBounds.height }, 90, 90, new PdfPen({ r: 0, g: 100, b: 0 }, 11));
        g.drawArc({ x: arcBounds.x - 10, y: arcBounds.y - 10, width: arcBounds.width, height: arcBounds.height }, 180, 90, new PdfPen({ r: 165, g: 42, b: 42 }, 11));
        g.drawArc({ x: arcBounds.x, y: arcBounds.y - 10, width: arcBounds.width, height: arcBounds.height }, 270, 90, new PdfPen({ r: 0, g: 100, b: 0 }, 11));
        // Draw a simple rectangle.
        const rectBounds: { x: number, y: number, width: number, height: number } = { x: 310, y: 280, width: 200, height: 100 };
        g.drawString('Simple Rectangle', headerFont, { x: 310, y: 255, width: 150, height: 100 }, darkBlueBrush);
        g.drawRectangle(rectBounds, new PdfPen({ r: 165, g: 42, b: 42 }, 11), greenBrush);
        // Draw ellipses that paginate across exactly two pages.
        g.drawString('Shape with pagination', headerFont, { x: 310, y: 395, width: 200, height: 30 }, darkBlueBrush);
        const layoutFormat: PdfLayoutFormat = new PdfLayoutFormat();
        layoutFormat.layout = PdfLayoutType.paginate;
        layoutFormat.break = PdfLayoutBreakType.fitPage;
        const brownEllipse: PdfShapeElement = {
            shape: { type: PdfShapeType.Ellipse, bounds: { x: 300, y: 430, width: 160, height: 1060 } },
            brush: brownBrush,
            layoutFormat: { layoutType: layoutFormat.layout, breakType: layoutFormat.break }
        };
        const greenEllipse: PdfShapeElement = {
            shape: { type: PdfShapeType.Ellipse, bounds: { x: 320, y: 460, width: 160, height: 1060 } },
            brush: greenBrush,
            layoutFormat: { layoutType: layoutFormat.layout, breakType: layoutFormat.break }
        };
        page.drawShapeElement(brownEllipse);
        page.drawShapeElement(greenEllipse);
        // Draw overlapping transparent rectangles on the last page.
        const page2: PdfPage = doc.getPage(doc.pageCount - 1);
        const g2: PdfGraphics = page2.graphics;
        g2.drawString('Transparent Rectangles', headerFont, { x: 50, y: 80, width: 200, height: 100 }, darkBlueBrush);
        let r: { x: number, y: number, width: number, height: number } = { x: 10, y: 150, width: 100, height: 100 };
        let p: PdfPen = new PdfPen({ r: 0, g: 0, b: 0 }, 1);
        g2.drawRectangle(r, p, new PdfBrush({ r: 0, g: 100, b: 0 }));
        r = { x: r.x + 20, y: r.y + 20, width: r.width, height: r.height };
        g2.setTransparency(0.7);
        g2.drawRectangle(r, new PdfPen({ r: 165, g: 42, b: 42 }, 1), new PdfBrush({ r: 165, g: 42, b: 42 }));
        r = { x: r.x + 20, y: r.y + 20, width: r.width, height: r.height };
        g2.setTransparency(0.5);
        g2.drawRectangle(r, p, new PdfBrush({ r: 0, g: 100, b: 0 }));
        r = { x: r.x + 20, y: r.y + 20, width: r.width, height: r.height };
        g2.setTransparency(0.25);
        g2.drawRectangle(r, new PdfPen({ r: 0, g: 0, b: 255 }, 1), new PdfBrush({ r: 128, g: 128, b: 128 }));
        r = { x: r.x + 20, y: r.y + 20, width: r.width, height: r.height };
        g2.setTransparency(0.1);
        g2.drawRectangle(r, p, new PdfBrush({ r: 0, g: 128, b: 0 }));
        // Save the document.
        doc.save('Shapes.pdf');
        doc.destroy();
    };
    // Builds the vertices of a regular polygon centered at the given point.
    function makeRegularPolygon(cx: number, cy: number, r: number, pointNum: number): Array<{ x: number, y: number }> {
        const pts: Array<{ x: number, y: number }> = [];
        const f: number = (360.0 / pointNum) * Math.PI / 180.0;
        for (let i: number = 0; i < pointNum; i++) {
            const theta: number = i * f;
            pts.push({ x: Math.cos(theta) * r + cx, y: Math.sin(theta) * r + cy });
        }
        return pts;
    }
};
