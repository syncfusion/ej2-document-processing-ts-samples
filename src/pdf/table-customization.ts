import { loadCultureFiles } from '../common/culture-loader';
import { Button } from '@syncfusion/ej2-buttons';
import { PdfBrush, PdfColor, PdfDashStyle, PdfDocument, PdfFont, PdfFontFamily, PdfFontStyle, PdfGrid, PdfGridBorder, PdfGridBorderType, PdfGridLayoutResult, PdfGridPen, PdfGridRow, PdfLayoutFormat, PdfLayoutType, PdfPage, PdfStandardFont, PdfStringFormat, PdfTextAlignment, PdfVerticalAlignment } from '@syncfusion/ej2-pdf';
import { ProductData, ProductSpecification, productDetail } from './data-source';
const blackColor: PdfColor = { r: 0, g: 0, b: 0 };
const whiteColor: PdfColor = { r: 255, g: 255, b: 255 };
const sectionSpacing: number = 20;
const primaryBlueColor: PdfColor = { r: 37, g: 99, b: 235 };
const darkBlueColor: PdfColor = { r: 30, g: 64, b: 175 };
const lightBlueColor: PdfColor = { r: 239, g: 246, b: 255 };
const borderGrayColor: PdfColor = { r: 148, g: 163, b: 184 };
const lightGrayColor: PdfColor = { r: 241, g: 245, b: 249 };
const darkGrayColor: PdfColor = { r: 51, g: 65, b: 85 };
const greenColor: PdfColor = { r: 21, g: 128, b: 61 };
const lightGreenColor: PdfColor = { r: 240, g: 253, b: 244 };
const redColor: PdfColor = { r: 220, g: 38, b: 38 };
const lightRedColor: PdfColor = { r: 254, g: 242, b: 242 };
const orangeColor: PdfColor = { r: 194, g: 65, b: 12 };
const lightOrangeColor: PdfColor = { r: 255, g: 247, b: 237 };
(window as any).default = (): void => {
    loadCultureFiles();
    // Generate the report when the button is clicked.
    const generateButton: Button = new Button();
    generateButton.appendTo('#generateBtn');
    generateButton.element.onclick = (): void => {
        generatePdf();
    };

    // Creates the product inventory report with four paginated sections.
    function generatePdf(): void {
        const document: PdfDocument = new PdfDocument();
        const products: ProductData[] = productDetail;
        // Paginate tables that exceed the remaining page height.
        const layoutFormat: PdfLayoutFormat = new PdfLayoutFormat();
        layoutFormat.layout = PdfLayoutType.paginate;
        let page: PdfPage = document.addPage();
        let nextY: number = 0;
        // Section 1: product inventory table.
        nextY = drawSectionHeader(page, nextY, 'Product Inventory Report',
            'Current product pricing, availability, and stock status.');
        const overviewResult: PdfGridLayoutResult = drawGrid(page, nextY, createProductInventoryGrid(products), layoutFormat);
        page = overviewResult.page;
        nextY = overviewResult.bounds.y + overviewResult.bounds.height + sectionSpacing;
        // Section 2: product details with nested specification tables.
        nextY = drawSectionHeader(page, nextY, 'Product Details',
            'Product information and technical specifications for every inventory item.');
        const detailsResult: PdfGridLayoutResult = drawGrid(page, nextY, createProductDetailsGrid(products), layoutFormat);
        page = detailsResult.page;
        nextY = detailsResult.bounds.y + detailsResult.bounds.height + sectionSpacing;
        // Section 3: inventory summary cards.
        nextY = drawSectionHeader(page, nextY, 'Inventory Summary',
            'Consolidated product availability and inventory value.');
        const summaryResult: PdfGridLayoutResult = drawGrid(page, nextY, createSummaryGrid(products), layoutFormat);
        page = summaryResult.page;
        nextY = summaryResult.bounds.y + summaryResult.bounds.height + sectionSpacing;
        // Section 4: low stock products table.
        nextY = drawSectionHeader(page, nextY, 'Low Stock Products',
            'Products that require immediate restocking attention.');
        const lowStockResult: PdfGridLayoutResult = drawGrid(page, nextY, createLowStockGrid(products), layoutFormat);
        page = lowStockResult.page;
        nextY = lowStockResult.bounds.y + lowStockResult.bounds.height + sectionSpacing;
        document.save('ProductInventoryReport.pdf');
        document.destroy();
    }
    // Draws a grid and returns the layout result used to position the next section.
    function drawGrid(page: PdfPage, y: number, grid: PdfGrid, layoutFormat: PdfLayoutFormat): PdfGridLayoutResult {
        const layoutResult: PdfGridLayoutResult = grid.draw(page, {
            x: 0,
            y: y,
            width: page.graphics.clientSize.width,
            height: page.graphics.clientSize.height - y
        }, layoutFormat);
        return layoutResult;
    }
    // Draws a section title with its description and returns the next drawing position.
    function drawSectionHeader(page: PdfPage, y: number, title: string, description: string): number {
        const titleFont: PdfFont = new PdfStandardFont(PdfFontFamily.helvetica, 18, PdfFontStyle.bold);
        const descriptionFont: PdfFont = new PdfStandardFont(PdfFontFamily.helvetica, 9, PdfFontStyle.regular);
        const pageWidth: number = page.graphics.clientSize.width;
        page.graphics.drawString(title, titleFont, { x: 0, y: y, width: pageWidth, height: 28 }, new PdfBrush(darkBlueColor));
        page.graphics.drawString(description, descriptionFont, { x: 0, y: y + 32, width: pageWidth, height: 24 }, new PdfBrush(darkGrayColor));
        return y + 62;
    }
    // Creates the product inventory grid with alternating row colors.
    function createProductInventoryGrid(products: ProductData[]): PdfGrid {
        const columnWidths: Map<number, number> = new Map<number, number>([
            [0, 72], [1, 130], [2, 77], [3, 65], [4, 65], [5, 80]
        ]);
        const rows: PdfGridRow[] = [createInventoryHeaderRow()];
        // Map product data to the display strings used in table cells.
        products.forEach((product: ProductData, index: number): void => {
            rows.push(createInventoryDataRow(product, index));
        });
        const grid: PdfGrid = new PdfGrid(6, columnWidths, rows);
        grid.style = {
            padding: { left: 5, right: 5, top: 6, bottom: 6 },
            textProperties: {
                font: new PdfStandardFont(PdfFontFamily.helvetica, 8, PdfFontStyle.regular),
                color: new PdfBrush(darkGrayColor)
            },
            border: createInventoryBorder()
        };
        return grid;
    }
    // Creates the header row of the inventory table.
    function createInventoryHeaderRow(): PdfGridRow {
        return {
            height: 30,
            cells: [
                createHeaderCell('Product ID'),
                createHeaderCell('Product'),
                createHeaderCell('Category'),
                createHeaderCell('Price'),
                createHeaderCell('Stock'),
                createHeaderCell('Status')
            ]
        };
    }
    // Creates a data row with alternating background color.
    function createInventoryDataRow(product: ProductData, rowIndex: number): PdfGridRow {
        const rowColor: PdfColor = rowIndex % 2 === 0 ? whiteColor : lightBlueColor;
        return {
            cells: [
                createDataCell(product.ProductID, rowColor),
                createDataCell(product.ProductName, rowColor),
                createDataCell(product.Category, rowColor),
                createDataCell('$' + product.Price.toLocaleString(), rowColor, createRightFormat()),
                createDataCell(product.Units.toString() + ' units', rowColor, createCenterFormat()),
                createStatusCell(product.Status)
            ]
        };
    }
    // Creates solid dark blue borders for the inventory table.
    function createInventoryBorder(): PdfGridBorder {
        return {
            type: PdfGridBorderType.Outside | PdfGridBorderType.InsideHorizontal | PdfGridBorderType.InsideVertical,
            pen: {
                width: 1,
                left: createBorderSide(darkBlueColor, PdfDashStyle.solid),
                right: createBorderSide(darkBlueColor, PdfDashStyle.solid),
                top: createBorderSide(darkBlueColor, PdfDashStyle.solid),
                bottom: createBorderSide(darkBlueColor, PdfDashStyle.solid)
            }
        };
    }
    // Creates the product details grid containing nested specification tables.
    function createProductDetailsGrid(products: ProductData[]): PdfGrid {
        const columnWidths: Map<number, number> = new Map<number, number>([[0, 145], [1, 365]]);
        const rows: PdfGridRow[] = [
            {
                height: 30,
                cells: [createHeaderCell('Product Information'), createHeaderCell('Technical Specifications')]
            }
        ];
        products.forEach((product: ProductData): void => {
            rows.push({
                cells: [
                    createProductInformationCell(product),
                    {
                        value: createSpecificationGrid(product.Specifications),
                        style: { padding: { left: 5, right: 5, top: 5, bottom: 5 } }
                    }
                ]
            });
        });
        const grid: PdfGrid = new PdfGrid(2, columnWidths, rows);
        grid.style = {
            padding: { left: 5, right: 5, top: 6, bottom: 6 },
            textProperties: {
                font: new PdfStandardFont(PdfFontFamily.helvetica, 8, PdfFontStyle.regular),
                color: new PdfBrush(darkGrayColor)
            },
            border: createProductDetailsBorder()
        };
        return grid;
    }
    // Creates the product information cell text with SKU, price and stock details.
    function createProductInformationCell(product: ProductData): any {
        return {
            value:
                product.ProductName +
                '\n\nSKU: ' + product.SKU +
                '\nCategory: ' + product.Category +
                '\nPrice: $' + product.Price.toLocaleString() +
                '\nStock: ' + product.Units.toString() + ' units' +
                '\nStatus: ' + product.Status,
            style: {
                background: new PdfBrush(lightBlueColor),
                padding: { left: 8, right: 8, top: 8, bottom: 8 },
                textProperties: {
                    font: new PdfStandardFont(PdfFontFamily.helvetica, 8, PdfFontStyle.bold),
                    color: new PdfBrush(darkBlueColor)
                }
            }
        };
    }
    // Creates a nested specification table for a single product.
    function createSpecificationGrid(specifications: ProductSpecification): PdfGrid {
        const columnWidths: Map<number, number> = new Map<number, number>([[0, 125], [1, 210]]);
        const rows: PdfGridRow[] = [
            {
                height: 22,
                cells: [createSpecificationHeaderCell('Specification'), createSpecificationHeaderCell('Value')]
            }
        ];
        Object.keys(specifications).forEach((key: string, index: number): void => {
            const rowColor: PdfColor = index % 2 === 0 ? lightGrayColor : whiteColor;
            rows.push({
                cells: [
                    {
                        value: key,
                        style: {
                            background: new PdfBrush(rowColor),
                            padding: { left: 4, right: 4, top: 4, bottom: 4 },
                            textProperties: {
                                font: new PdfStandardFont(PdfFontFamily.helvetica, 7, PdfFontStyle.bold),
                                color: new PdfBrush(darkGrayColor)
                            }
                        }
                    },
                    {
                        value: specifications[key],
                        style: {
                            background: new PdfBrush(rowColor),
                            padding: { left: 4, right: 4, top: 4, bottom: 4 }
                        }
                    }
                ]
            });
        });
        const grid: PdfGrid = new PdfGrid(2, columnWidths, rows);
        grid.style = {
            padding: { left: 4, right: 4, top: 4, bottom: 4 },
            textProperties: {
                font: new PdfStandardFont(PdfFontFamily.helvetica, 7, PdfFontStyle.regular),
                color: new PdfBrush(darkGrayColor)
            },
            border: createSpecificationBorder()
        };
        return grid;
    }
    // Creates solid blue borders for the product details table.
    function createProductDetailsBorder(): PdfGridBorder {
        return {
            type: PdfGridBorderType.Outside | PdfGridBorderType.InsideHorizontal,
            pen: {
                width: 1,
                left: createBorderSide(primaryBlueColor, PdfDashStyle.solid),
                right: createBorderSide(primaryBlueColor, PdfDashStyle.solid),
                top: createBorderSide(primaryBlueColor, PdfDashStyle.solid),
                bottom: createBorderSide(primaryBlueColor, PdfDashStyle.solid)
            }
        };
    }
    // Creates dotted gray borders for the nested specification tables.
    function createSpecificationBorder(): PdfGridBorder {
        return {
            type: PdfGridBorderType.Outside | PdfGridBorderType.InsideHorizontal | PdfGridBorderType.InsideVertical,
            pen: {
                width: 0.6,
                left: createBorderSide(borderGrayColor, PdfDashStyle.dot),
                right: createBorderSide(borderGrayColor, PdfDashStyle.dot),
                top: createBorderSide(borderGrayColor, PdfDashStyle.dot),
                bottom: createBorderSide(borderGrayColor, PdfDashStyle.dot)
            }
        };
    }
    // Creates the summary grid with totals computed from the product list.
    function createSummaryGrid(products: ProductData[]): PdfGrid {
        const totalProducts: number = products.length;
        const totalUnits: number = products.reduce((total: number, product: ProductData): number => {
            return total + product.Units;
        }, 0);
        const lowStockProducts: number = products.filter((product: ProductData): boolean => {
            return product.Status === 'Low Stock';
        }).length;
        const inventoryValue: number = products.reduce((total: number, product: ProductData): number => {
            return total + product.Price * product.Units;
        }, 0);
        const columnWidths: Map<number, number> = new Map<number, number>([[0, 127], [1, 127], [2, 127], [3, 127]]);
        const rows: PdfGridRow[] = [
            {
                cells: [
                    createSummaryCell('Products', totalProducts.toString(), lightBlueColor, darkBlueColor),
                    createSummaryCell('Available Units', totalUnits.toString(), lightGreenColor, greenColor),
                    createSummaryCell('Low Stock', lowStockProducts.toString(), lightOrangeColor, orangeColor),
                    createSummaryCell('Inventory Value', '$' + inventoryValue.toLocaleString(), lightGrayColor, darkGrayColor)
                ]
            }
        ];
        const grid: PdfGrid = new PdfGrid(4, columnWidths, rows);
        // Summary cards are borderless.
        grid.style = {
            padding: { left: 8, right: 8, top: 12, bottom: 12 },
            border: { type: PdfGridBorderType.None, pen: { width: 0 } }
        };
        return grid;
    }
    // Creates a single summary card cell with label and value.
    function createSummaryCell(label: string, value: string, backgroundColor: PdfColor, textColor: PdfColor): any {
        return {
            value: label + '\n\n' + value,
            style: {
                background: new PdfBrush(backgroundColor),
                padding: { left: 8, right: 8, top: 12, bottom: 12 },
                textProperties: {
                    font: new PdfStandardFont(PdfFontFamily.helvetica, 10, PdfFontStyle.bold),
                    color: new PdfBrush(textColor)
                },
                format: createCenterFormat()
            }
        };
    }
    // Creates the low stock products grid with dashed orange borders.
    function createLowStockGrid(products: ProductData[]): PdfGrid {
        const lowStockProducts: ProductData[] = products.filter((product: ProductData): boolean => {
            return product.Status === 'Low Stock';
        });
        const columnWidths: Map<number, number> = new Map<number, number>([[0, 90], [1, 180], [2, 100], [3, 70], [4, 70]]);
        const rows: PdfGridRow[] = [
            {
                height: 28,
                cells: [
                    createLowStockHeaderCell('Product ID'),
                    createLowStockHeaderCell('Product'),
                    createLowStockHeaderCell('Category'),
                    createLowStockHeaderCell('Units'),
                    createLowStockHeaderCell('Status')
                ]
            }
        ];
        lowStockProducts.forEach((product: ProductData, index: number): void => {
            const rowColor: PdfColor = index % 2 === 0 ? whiteColor : lightOrangeColor;
            rows.push({
                cells: [
                    createDataCell(product.ProductID, rowColor),
                    createDataCell(product.ProductName, rowColor),
                    createDataCell(product.Category, rowColor),
                    createDataCell(product.Units.toString(), rowColor, createCenterFormat()),
                    createDataCell(product.Status, rowColor, createCenterFormat())
                ]
            });
        });
        const grid: PdfGrid = new PdfGrid(5, columnWidths, rows);
        grid.style = {
            padding: { left: 5, right: 5, top: 6, bottom: 6 },
            textProperties: {
                font: new PdfStandardFont(PdfFontFamily.helvetica, 8, PdfFontStyle.regular),
                color: new PdfBrush(darkGrayColor)
            },
            border: {
                type: PdfGridBorderType.Outside | PdfGridBorderType.InsideHorizontal,
                pen: {
                    width: 1,
                    left: createBorderSide(orangeColor, PdfDashStyle.dash),
                    right: createBorderSide(orangeColor, PdfDashStyle.dash),
                    top: createBorderSide(orangeColor, PdfDashStyle.dash),
                    bottom: createBorderSide(orangeColor, PdfDashStyle.dash)
                }
            }
        };
        return grid;
    }
    // Creates a blue table header cell with white bold text.
    function createHeaderCell(value: string): any {
        return {
            value,
            style: {
                background: new PdfBrush(primaryBlueColor),
                padding: { left: 5, right: 5, top: 7, bottom: 7 },
                textProperties: {
                    font: new PdfStandardFont(PdfFontFamily.helvetica, 8, PdfFontStyle.bold),
                    color: new PdfBrush(whiteColor)
                },
                format: createCenterFormat()
            }
        };
    }
    // Creates a dark gray header cell for the nested specification tables.
    function createSpecificationHeaderCell(value: string): any {
        return {
            value,
            style: {
                background: new PdfBrush(darkGrayColor),
                padding: { left: 4, right: 4, top: 5, bottom: 5 },
                textProperties: {
                    font: new PdfStandardFont(PdfFontFamily.helvetica, 7, PdfFontStyle.bold),
                    color: new PdfBrush(whiteColor)
                },
                format: createCenterFormat()
            }
        };
    }
    // Creates an orange header cell for the low stock table.
    function createLowStockHeaderCell(value: string): any {
        return {
            value,
            style: {
                background: new PdfBrush(orangeColor),
                padding: { left: 5, right: 5, top: 6, bottom: 6 },
                textProperties: {
                    font: new PdfStandardFont(PdfFontFamily.helvetica, 8, PdfFontStyle.bold),
                    color: new PdfBrush(whiteColor)
                },
                format: createCenterFormat()
            }
        };
    }
    // Creates a plain data cell with the given background color.
    function createDataCell(value: string, backgroundColor: PdfColor, format?: PdfStringFormat): any {
        return {
            value,
            style: {
                background: new PdfBrush(backgroundColor),
                padding: { left: 5, right: 5, top: 6, bottom: 6 },
                format
            }
        };
    }
    // Creates a status cell colored green for in stock and red otherwise.
    function createStatusCell(status: string): any {
        const isInStock: boolean = status === 'In Stock';
        return {
            value: status,
            style: {
                background: new PdfBrush(isInStock ? lightGreenColor : lightRedColor),
                padding: { left: 5, right: 5, top: 6, bottom: 6 },
                textProperties: {
                    font: new PdfStandardFont(PdfFontFamily.helvetica, 8, PdfFontStyle.bold),
                    color: new PdfBrush(isInStock ? greenColor : redColor)
                },
                format: createCenterFormat()
            }
        };
    }
    // Creates a single border side with color and dash style.
    function createBorderSide(color: PdfColor = blackColor, style: PdfDashStyle = PdfDashStyle.solid): PdfGridPen {
        return { color, style };
    }
    // Creates a centered text alignment format.
    function createCenterFormat(): PdfStringFormat {
        return new PdfStringFormat(PdfTextAlignment.center, PdfVerticalAlignment.middle);
    }
    // Creates a right text alignment format.
    function createRightFormat(): PdfStringFormat {
        return new PdfStringFormat(PdfTextAlignment.right, PdfVerticalAlignment.middle);
    }
};