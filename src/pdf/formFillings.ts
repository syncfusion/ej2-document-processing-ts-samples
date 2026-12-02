import { loadCultureFiles } from '../common/culture-loader';
import { Button, CheckBox } from '@syncfusion/ej2-buttons';
import { DatePicker } from '@syncfusion/ej2-calendars';
import { DropDownList } from '@syncfusion/ej2-dropdowns';
import { TextBox } from '@syncfusion/ej2-inputs';
import { PdfBarcodeField, PdfBarcodeSymbology, PdfBarcodeValueFormat, PdfBrush, PdfCheckBoxField, PdfComboBoxField, PdfDocument, PdfFontFamily, PdfFontStyle, PdfForm, PdfQRErrorCorrectionLevel, PdfRadioButtonListField, PdfStandardFont, PdfTextBoxField, Rectangle } from '@syncfusion/ej2-pdf';
const templateUrl: string = 'https://cdn.syncfusion.com/content/pdf-resources/form-filling-document.pdf';
// State options defined by the template's combo box field.
const stateOptions: string[] = ['Alabama', 'Alaska', 'Arizona', 'Arkansas', 'California', 'Colorado', 'Connecticut', 'Delaware', 'Florida', 'Georgia', 'Hawaii', 'Idaho', 'Illinois', 'Indiana', 'Iowa', 'Kansas', 'Kentucky', 'Louisiana', 'Maine', 'Maryland', 'Massachusetts', 'Michigan', 'Minnesota', 'Mississippi', 'Missouri', 'Montana', 'Nebraska', 'Nevada', 'New Jersey', 'New Mexico', 'New York', 'North Carolina', 'North Dakota', 'Ohio', 'Oklahoma', 'Oregon', 'Pennsylvania', 'South Carolina', 'South Dakota', 'Tennessee', 'Texas', 'Utah', 'Vermont', 'Virginia', 'Washington', 'West Virginia', 'Wisconsin', 'Wyoming'];
(window as any).default = (): void => {
    loadCultureFiles();
    let viewBusy: boolean = false;
    let fillBusy: boolean = false;
    // Create the input controls with default values.
    const nameTextBox: TextBox = new TextBox({ value: 'John Milton', placeholder: 'Enter your name', width: '100%' });
    nameTextBox.appendTo('#name');
    const emailTextBox: TextBox = new TextBox({ value: 'john.milton@example.com', placeholder: 'Enter your email', width: '100%' });
    emailTextBox.appendTo('#email');
    const genderDropDown: DropDownList = new DropDownList({ dataSource: ['Male', 'Female', 'Other'], value: 'Male', width: '100%' });
    genderDropDown.appendTo('#gender');
    const stateDropDown: DropDownList = new DropDownList({ dataSource: ['Alabama', 'Alaska', 'Arizona', 'Arkansas', 'California'], value: 'Alabama', width: '100%' });
    stateDropDown.appendTo('#state');
    const dobPicker: DatePicker = new DatePicker({ value: new Date(2012, 11, 5), format: 'yyyy-MM-dd', width: '100%' });
    dobPicker.appendTo('#dob');
    const barcodeDropDown: DropDownList = new DropDownList({ dataSource: ['PDF417', 'QR', 'DataMatrix'], value: 'QR', width: '100%' });
    barcodeDropDown.appendTo('#barcodeSymbology');
    const newsletterCheckBox: CheckBox = new CheckBox({});
    newsletterCheckBox.appendTo('#newsletter');
    // Create the action buttons.
    const viewButton: Button = new Button();
    viewButton.appendTo('#btnViewTemplate');
    const fillButton: Button = new Button();
    fillButton.appendTo('#btnFillForm');
    const flattenButton: Button = new Button();
    flattenButton.appendTo('#btnFillFlatten');
    viewButton.element.onclick = (): void => {
        void viewPdf();
    };
    fillButton.element.onclick = (): void => {
        void fillPdf('fill');
    };
    flattenButton.element.onclick = (): void => {
        void fillPdf('flatten');
    };
    // Downloads the template PDF, fills its form fields and adds both barcodes.
    async function fillPdf(mode: 'fill' | 'flatten'): Promise<void> {
        if (fillBusy) {
            return;
        }
        fillBusy = true;
        setButtonsDisabled(true);
        try {
            const pdfBytes: Uint8Array = await fetchAsUint8Array(templateUrl);
            const values: { name: string, gender: string, dob: string, email: string, state: string, newsletter: boolean, barcodeSymbology: string } = getFormValues();
            const applicationId: string = createApplicationId();
            const pdfDocument: PdfDocument = new PdfDocument(pdfBytes);
            const form: PdfForm = pdfDocument.form;
            fillTemplateFields(form, values);
            addApplicationTrackingSection(pdfDocument, form, applicationId, values.barcodeSymbology);
            // Draw the form-data barcode directly on the PDF page before flattening.
            addFormDataBarcode(pdfDocument, form, values);
            if (mode === 'flatten') {
                pdfDocument.flatten = true;
            }
            pdfDocument.save(mode === 'flatten' ? 'FormFillFlatten.pdf' : 'FormFillings.pdf');
            pdfDocument.destroy();
        } catch (error) {
            console.error(error);
            alert('Failed to fill the PDF.');
        } finally {
            fillBusy = false;
            setButtonsDisabled(false);
        }
    }
    // Writes the input values into the template form fields by name.
    function fillTemplateFields(form: PdfForm, values: { name: string, gender: string, dob: string, email: string, state: string, newsletter: boolean, barcodeSymbology: string }): void {
        const nameField: PdfTextBoxField | undefined = findByName(form, 'name') as PdfTextBoxField | undefined;
        if (nameField) {
            nameField.text = values.name;
            nameField.setAppearance(true);
        }
        const genderField: PdfRadioButtonListField | undefined = findByName(form, 'gender') as PdfRadioButtonListField | undefined;
        if (genderField) {
            switch (values.gender) {
                case 'Male':
                    genderField.selectedIndex = 0;
                    break;
                case 'Other':
                    genderField.selectedIndex = 1;
                    break;
                case 'Female':
                    genderField.selectedIndex = 2;
                    break;
            }
            genderField.setAppearance(true);
        }
        const dobField: PdfTextBoxField | undefined = findByName(form, 'dob') as PdfTextBoxField | undefined;
        if (dobField) {
            dobField.text = values.dob;
            dobField.setAppearance(true);
        }
        const emailField: PdfTextBoxField | undefined = findByName(form, 'email') as PdfTextBoxField | undefined;
        if (emailField) {
            emailField.text = values.email;
            emailField.setAppearance(true);
        }
        const stateField: PdfComboBoxField | undefined = findByName(form, 'state') as PdfComboBoxField | undefined;
        if (stateField) {
            selectComboBoxValue(stateField, values.state);
            stateField.setAppearance(true);
        }
        const newsletterField: PdfCheckBoxField | undefined = findByName(form, 'newsletter') as PdfCheckBoxField | undefined;
        if (newsletterField) {
            newsletterField.checked = values.newsletter;
            newsletterField.setAppearance(true);
        }
    }
    // Adds the application ID text field and its independent square barcode.
    function addApplicationTrackingSection(pdfDocument: PdfDocument, form: PdfForm, applicationId: string, symbologyName: string): void {
        const page = pdfDocument.getPage(0);
        const graphics = page.graphics;
        const labelX = 425;
        const valueX = 500;
        const applicationIdY = 268;
        const barcodeY = 295;
        const labelFont: PdfStandardFont = new PdfStandardFont(PdfFontFamily.helvetica, 9, PdfFontStyle.bold);
        const valueFont: PdfStandardFont = new PdfStandardFont(PdfFontFamily.helvetica, 9, PdfFontStyle.bold);
        const textBrush: PdfBrush = new PdfBrush({ r: 0, g: 0, b: 0 });
        graphics.drawString('Application ID :', labelFont, { x: labelX, y: applicationIdY, width: 80, height: 20 }, textBrush);
        // The application ID field is always flattened into page content.
        const applicationIdField: PdfTextBoxField = new PdfTextBoxField(page, 'ApplicationId', {
            x: valueX,
            y: applicationIdY - 4,
            width: 50,
            height: 20
        });
        applicationIdField.text = applicationId;
        applicationIdField.font = valueFont;
        applicationIdField.border.width = 0;
        applicationIdField.readOnly = true;
        applicationIdField.setAppearance(true);
        applicationIdField.flatten = true;
        form.add(applicationIdField);
        // Keep the Application ID barcode square for every selected symbology.
        const barcodeSettings: { bounds: Rectangle, options: { symbology: PdfBarcodeSymbology, xDimention: number, errorCorrectionLevel?: PdfQRErrorCorrectionLevel } } = getBarcodeSettings(symbologyName, 440, 280);
        const barcodeField: PdfBarcodeField = new PdfBarcodeField(page, 'ApplicationBarcode', barcodeSettings.bounds, {
            fields: ['ApplicationId'],
            valueFormat: PdfBarcodeValueFormat.TabDelimited,
            barcodeOptions: barcodeSettings.options
        });
        barcodeField.setAppearance(true);
        form.add(barcodeField);
    }
    // Adds a second barcode containing all current form values.
    function addFormDataBarcode(pdfDocument: PdfDocument, form: PdfForm, values: { name: string, gender: string, dob: string, email: string, state: string, newsletter: boolean, barcodeSymbology: string }): void {
        const page = pdfDocument.getPage(0);
        const graphics = page.graphics;
        const contentFont: PdfStandardFont = new PdfStandardFont(PdfFontFamily.helvetica, 10);
        const brush: PdfBrush = new PdfBrush({ r: 0, g: 0, b: 0 });
        const barcodeX = 225;
        const barcodeY = 670;
        // Display the explanation beside the barcode as shown in the reference layout.
        graphics.drawString('Form data is encoded in this', contentFont, { x: 48, y: 676, width: 135, height: 12 }, brush);
        graphics.drawString('barcode. Scan to access', contentFont, { x: 48, y: 688, width: 135, height: 12 }, brush);
        graphics.drawString('the details.', contentFont, { x: 48, y: 700, width: 135, height: 12 }, brush);
        // QR, PDF417 and Data Matrix barcodes encode the values from the existing form fields.
        const barcodeSettings: { bounds: Rectangle, options: { symbology: PdfBarcodeSymbology, xDimention: number, errorCorrectionLevel?: PdfQRErrorCorrectionLevel, includeFieldNames?: boolean } } = getFormDataBarcodeSettings(values.barcodeSymbology, barcodeX, barcodeY);
        const formDataBarcode: PdfBarcodeField = new PdfBarcodeField(page, 'FormDataBarcode', barcodeSettings.bounds, {
            fields: ['name', 'gender', 'dob', 'email', 'state', 'newsletter'],
            valueFormat: PdfBarcodeValueFormat.TabDelimited,
            barcodeOptions: barcodeSettings.options
        });
        formDataBarcode.setAppearance(true);
        formDataBarcode.flatten = true;
        form.add(formDataBarcode);
    }
    // Returns square Application ID barcode bounds and options for the selected symbology.
    function getBarcodeSettings(symbologyName: string, x: number, y: number): { bounds: Rectangle, options: { symbology: PdfBarcodeSymbology, xDimention: number, errorCorrectionLevel?: PdfQRErrorCorrectionLevel } } {
        if (symbologyName === 'PDF417') {
            return {
                bounds: { x: x - 22, y: y + 10, width: 120, height: 45 },
                options: { symbology: PdfBarcodeSymbology.PDF417, xDimention: 2 },
            };
        }
        if (symbologyName === 'DataMatrix') {
            return {
                bounds: { x: x, y: y + 5, width: 80, height: 80 },
                options: { symbology: PdfBarcodeSymbology.DataMatrix, xDimention: 4 },
            };
        }
        return {
            bounds: { x: x, y: y, width: 90, height: 90 },
            options: { symbology: PdfBarcodeSymbology.QR, xDimention: 4, errorCorrectionLevel: PdfQRErrorCorrectionLevel.Medium },
        };
    }
    // Returns the bounds and options for the form-data barcode.
    function getFormDataBarcodeSettings(symbologyName: string, x: number, y: number): { bounds: Rectangle, options: { symbology: PdfBarcodeSymbology, xDimention: number, errorCorrectionLevel?: PdfQRErrorCorrectionLevel, includeFieldNames?: boolean } } {
        if (symbologyName === 'PDF417') {
            return {
                bounds: { x: x, y: y, width: 150, height: 65 },
                options: {
                    symbology: PdfBarcodeSymbology.PDF417,
                    xDimention: 1,
                    includeFieldNames: true,
                },
            };
        }
        if (symbologyName === 'DataMatrix') {
            return {
                bounds: { x: x - 5, y: 670, width: 80, height: 80 },
                options: {
                    symbology: PdfBarcodeSymbology.DataMatrix,
                    xDimention: 4,
                    includeFieldNames: true,
                },
            };
        }
        return {
            bounds: { x: x - 15, y: y - 2, width: 80, height: 80 },
            options: {
                symbology: PdfBarcodeSymbology.QR,
                xDimention: 2,
                errorCorrectionLevel: PdfQRErrorCorrectionLevel.Medium,
                includeFieldNames: true,
            },
        };
    }
    // Selects the combo box item matching the given value.
    function selectComboBoxValue(field: PdfComboBoxField, value: string): void {
        const index: number = stateOptions.indexOf(value);
        if (index >= 0 && index < field.itemsCount) {
            field.selectedIndex = index;
        }
    }
    // Downloads the unfilled template PDF for viewing.
    async function viewPdf(): Promise<void> {
        if (viewBusy) {
            return;
        }
        viewBusy = true;
        setButtonsDisabled(true);
        try {
            const pdfBytes: Uint8Array = await fetchAsUint8Array(templateUrl);
            downloadBlob(new Blob([pdfBytes.buffer as ArrayBuffer], { type: 'application/pdf' }), 'FormFillings.pdf');
        } catch (error) {
            console.error(error);
            alert('Failed to load the PDF.');
        } finally {
            viewBusy = false;
            setButtonsDisabled(false);
        }
    }
    // Reads the current values of all input controls.
    function getFormValues(): { name: string, gender: string, dob: string, email: string, state: string, newsletter: boolean, barcodeSymbology: string } {
        let dob: string = '';
        if (dobPicker.value) {
            const date: Date = dobPicker.value;
            dob = pad(date.getMonth() + 1) + '/' + pad(date.getDate()) + '/' + date.getFullYear();
        }
        return {
            name: nameTextBox.value || '',
            gender: String(genderDropDown.value || 'Male'),
            dob,
            email: emailTextBox.value || '',
            state: String(stateDropDown.value || ''),
            newsletter: newsletterCheckBox.checked,
            barcodeSymbology: String(barcodeDropDown.value || 'QR')
        };
    }
    // Creates a random six-digit application ID.
    function createApplicationId(): string {
        return Math.floor(100000 + Math.random() * 900000).toString();
    }
    // Pads single-digit numbers with a leading zero.
    function pad(value: number): string {
        return value < 10 ? '0' + value : String(value);
    }
    // Finds a form field by its name.
    function findByName(form: PdfForm, name: string): unknown {
        for (let index: number = 0; index < form.count; index++) {
            const field = form.fieldAt(index);
            if (field && field.name === name) {
                return field;
            }
        }
        return undefined;
    }
    // Enables or disables the action buttons during processing.
    function setButtonsDisabled(disabled: boolean): void {
        viewButton.disabled = disabled;
        fillButton.disabled = disabled;
        flattenButton.disabled = disabled;
    }
    // Triggers a browser download for the given blob.
    function downloadBlob(blob: Blob, fileName: string): void {
        const objectUrl: string = URL.createObjectURL(blob);
        const anchor: HTMLAnchorElement = document.createElement('a');
        anchor.href = objectUrl;
        anchor.download = fileName;
        document.body.appendChild(anchor);
        anchor.click();
        document.body.removeChild(anchor);
        URL.revokeObjectURL(objectUrl);
    }
    // Fetches a URL and returns its content as raw bytes.
    async function fetchAsUint8Array(url: string): Promise<Uint8Array> {
        const response: Response = await fetch(url, { cache: 'no-cache' });
        if (!response.ok) {
            throw new Error('Failed to fetch ' + url + ': ' + response.status + ' ' + response.statusText);
        }
        return new Uint8Array(await response.arrayBuffer());
    }
    (window as any).viewPdf = viewPdf;
    (window as any).fillPdf = fillPdf;
};