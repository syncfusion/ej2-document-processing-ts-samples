import { loadCultureFiles } from '../common/culture-loader';
import { Button } from '@syncfusion/ej2-buttons';
import { WordDocument, ParagraphAlignment, Paragraph, Section, TextRange } from '@syncfusion/ej2-docx';
import { MathFunctionType, MathScriptType, MathStyleType, OfficeMath, OfficeMathAccent, OfficeMathDelimiter, OfficeMathFraction, OfficeMathFunction, OfficeMathMatrix, OfficeMathMatrixRow, OfficeMathNArray, OfficeMathRunElement, OfficeMathScript } from '@syncfusion/ej2-office-common';

async function generate(): Promise<void> {
    const doc = WordDocument.create();
    const section = doc.lastSection;
    let paragraph: Paragraph = section.body.appendParagraph();
    const textRange: TextRange = paragraph.appendText('Mathematical equations');
    textRange.characterFormat.fontSize = 28;
    paragraph.paragraphFormat.horizontalAlignment = ParagraphAlignment.Center;
    paragraph.paragraphFormat.afterSpacing = 12;

    paragraph = addParagraph(section, 'This is an expansion of the sum (1+X) to the power of n.');
    createSumToThePowerOfN(doc, paragraph);
    paragraph = addParagraph(section, 'This is a Fourier series for the function of period 2L');
    createFourierSeries(doc, paragraph);
    paragraph = addParagraph(section, 'This is an expansion of triple scalar product');
    createTripleScalarProduct(doc, paragraph);
    paragraph = addParagraph(section, 'This is an expansion of gamma function');
    createGammaFunction(doc, paragraph);
    paragraph = addParagraph(section, 'This is an expansion of vector relation');
    createVectorRelation(doc, paragraph);
    doc.save('MathematicalEquations.docx');
}

/** Adds descriptive text and returns a new paragraph for an equation. */
function addParagraph(section: Section, text: string): Paragraph {
    const description: Paragraph = section.body.appendParagraph();
    description.appendText(text);
    description.paragraphFormat.afterSpacing = 12;
    description.paragraphFormat.beforeSpacing = 12;

    const equationParagraph: Paragraph = section.body.appendParagraph();
    equationParagraph.paragraphFormat.afterSpacing = 12;
    return equationParagraph;
}

/** Adds a native TextRange to an Office Math equation. */
function addMathText(
    document: any,
    officeMath: OfficeMath,
    text: string
): OfficeMathRunElement {
    const runElement: OfficeMathRunElement = officeMath.functions.add(
        MathFunctionType.RunElement
    ) as OfficeMathRunElement;
    const run: TextRange = new TextRange(document);
    runElement.item = run;
    run.text = text;
    return runElement;
}

/** Adds a subscript or superscript function. */
function addMathScript(
    officeMath: OfficeMath,
    scriptType: MathScriptType
): OfficeMathScript {
    const script: OfficeMathScript = officeMath.functions.add(
        MathFunctionType.SubSuperscript
    ) as OfficeMathScript;
    script.scriptType = scriptType;
    return script;
}

/** Adds an accent equation. */
function addMathAccent(
    document: any,
    officeMath: OfficeMath,
    accentCharacter: string,
    text: string
): void {
    const accent: OfficeMathAccent = officeMath.functions.add(
        MathFunctionType.Accent
    ) as OfficeMathAccent;
    accent.accentCharacter = accentCharacter;
    addMathText(document, accent.equation, text);
}

/** Creates an expansion of the sum (1 + x) to the power of n. */
function createSumToThePowerOfN(
    document: any,
    paragraph: Paragraph
): void {
    const math = paragraph.appendMath();

    let officeMath: OfficeMath = math.mathParagraph.maths.add();
    let script: OfficeMathScript = addMathScript(
        officeMath,
        MathScriptType.Superscript
    );

    const delimiter: OfficeMathDelimiter = script.equation.functions.add(
        MathFunctionType.Delimiter
    ) as OfficeMathDelimiter;
    officeMath = delimiter.equations.add();
    addMathText(document, officeMath, '1+x');
    addMathText(document, script.script, 'n');

    officeMath = math.mathParagraph.maths.add();
    addMathText(document, officeMath, '=1+');

    let fraction: OfficeMathFraction = math.mathParagraph.maths
        .add()
        .functions.add(MathFunctionType.Fraction) as OfficeMathFraction;
    addMathText(document, fraction.numerator, 'nx');
    addMathText(document, fraction.denominator, '1!');

    officeMath = math.mathParagraph.maths.add();
    addMathText(document, officeMath, '+');

    fraction = math.mathParagraph.maths
        .add()
        .functions.add(MathFunctionType.Fraction) as OfficeMathFraction;
    addMathText(document, fraction.numerator, 'n');

    const numeratorDelimiter: OfficeMathDelimiter = fraction.numerator.functions.add(
        MathFunctionType.Delimiter
    ) as OfficeMathDelimiter;
    addMathText(document, numeratorDelimiter.equations.add(), 'n-1');

    script = fraction.numerator.functions.add(
        MathFunctionType.SubSuperscript
    ) as OfficeMathScript;
    script.scriptType = MathScriptType.Superscript;
    addMathText(document, script.equation, 'x');
    addMathText(document, script.script, '2');
    addMathText(document, fraction.denominator, '2!');

    addMathText(document, math.mathParagraph.maths.add(), '+...');
}

/** Creates a Fourier series equation. */
function createFourierSeries(
    document: any,
    paragraph: Paragraph
): void {
    const math = paragraph.appendMath();

    let officeMath: OfficeMath = math.mathParagraph.maths.add();
    addMathText(document, officeMath, 'f');

    let delimiter: OfficeMathDelimiter = math.mathParagraph.maths
        .add()
        .functions.add(MathFunctionType.Delimiter) as OfficeMathDelimiter;
    addMathText(document, delimiter.equations.add(), 'x');
    addMathText(document, math.mathParagraph.maths.add(), '=');

    let script: OfficeMathScript = addMathScript(
        math.mathParagraph.maths.add(),
        MathScriptType.Subscript
    );
    addMathText(document, script.equation, 'a');
    addMathText(document, script.script, '0');
    addMathText(document, math.mathParagraph.maths.add(), '+');

    const nArray: OfficeMathNArray = math.mathParagraph.maths
        .add()
        .functions.add(MathFunctionType.NArray) as OfficeMathNArray;
    nArray.nArrayCharacter = '∑';
    nArray.hasGrow = true;
    addMathText(document, nArray.subscript, 'n=1');
    addMathText(document, nArray.superscript, '∞');

    delimiter = nArray.equation.functions.add(
        MathFunctionType.Delimiter
    ) as OfficeMathDelimiter;
    officeMath = delimiter.equations.add();

    script = addMathScript(officeMath, MathScriptType.Subscript);
    addMathText(document, script.equation, 'a');
    addMathText(document, script.script, 'n');

    let mathFunction: OfficeMathFunction = officeMath.functions.add(
        MathFunctionType.Function
    ) as OfficeMathFunction;
    let run: OfficeMathRunElement = addMathText(
        document,
        mathFunction.functionName,
        'cos'
    );
    run.mathFormat.style = MathStyleType.Regular;

    let fraction: OfficeMathFraction = mathFunction.equation.functions.add(
        MathFunctionType.Fraction
    ) as OfficeMathFraction;
    addMathText(document, fraction.numerator, 'nπx');
    addMathText(document, fraction.denominator, 'L');

    addMathText(document, officeMath, '+');
    script = addMathScript(officeMath, MathScriptType.Subscript);
    addMathText(document, script.equation, 'b');
    addMathText(document, script.script, 'n');

    mathFunction = officeMath.functions.add(
        MathFunctionType.Function
    ) as OfficeMathFunction;
    run = addMathText(document, mathFunction.functionName, 'sin');
    run.mathFormat.style = MathStyleType.Regular;

    fraction = mathFunction.equation.functions.add(
        MathFunctionType.Fraction
    ) as OfficeMathFraction;
    addMathText(document, fraction.numerator, 'nπx');
    addMathText(document, fraction.denominator, 'L');
}

/** Creates an expansion of the triple scalar product. */
function createTripleScalarProduct(
    document: any,
    paragraph: Paragraph
): void {
    const math = paragraph.appendMath();
    let officeMath: OfficeMath = math.mathParagraph.maths.add();

    let run: OfficeMathRunElement = addMathText(document, officeMath, 'A·B×C');
    run.mathFormat.style = MathStyleType.Bold;
    run = addMathText(document, officeMath, '=');
    run.mathFormat.style = MathStyleType.Bold;
    run = addMathText(document, officeMath, 'A×B·C');
    run.mathFormat.style = MathStyleType.Bold;
    addMathText(document, officeMath, '=');

    const delimiter: OfficeMathDelimiter = officeMath.functions.add(
        MathFunctionType.Delimiter
    ) as OfficeMathDelimiter;
    delimiter.beginCharacter = '|';
    delimiter.endCharacter = '|';
    officeMath = delimiter.equations.add();

    const matrix: OfficeMathMatrix = officeMath.functions.add(
        MathFunctionType.Matrix
    ) as OfficeMathMatrix;
    matrix.columns.add();
    matrix.columns.add();
    matrix.columns.add();

    addMatrixRowValues(document, matrix.rows.add(), 'A');
    addMatrixRowValues(document, matrix.rows.add(), 'B');
    addMatrixRowValues(document, matrix.rows.add(), 'C');
}

/** Creates a vector relation equation. */
function createVectorRelation(
    document: any,
    paragraph: Paragraph
): void {
    const math = paragraph.appendMath();

    addMathAccent(document, math.mathParagraph.maths.add(), '⃗', 'A');
    addMathText(document, math.mathParagraph.maths.add(), '·');
    addMathAccent(document, math.mathParagraph.maths.add(), '⃗', 'B');
    addMathText(document, math.mathParagraph.maths.add(), '×');
    addMathAccent(document, math.mathParagraph.maths.add(), '⃗', 'C');
    addMathText(document, math.mathParagraph.maths.add(), '=');
    addMathAccent(document, math.mathParagraph.maths.add(), '⃗', 'A');
    addMathText(document, math.mathParagraph.maths.add(), '×');
    addMathAccent(document, math.mathParagraph.maths.add(), '⃗', 'B');
    addMathText(document, math.mathParagraph.maths.add(), '·');
    addMathAccent(document, math.mathParagraph.maths.add(), '⃗', 'C');
}

/** Creates an expansion of the gamma function. */
function createGammaFunction(
    document: any,
    paragraph: Paragraph
): void {
    const math = paragraph.appendMath();

    let run: OfficeMathRunElement = addMathText(
        document,
        math.mathParagraph.maths.add(),
        'Γ'
    );
    run.mathFormat.style = MathStyleType.Regular;

    let delimiter: OfficeMathDelimiter = math.mathParagraph.maths
        .add()
        .functions.add(MathFunctionType.Delimiter) as OfficeMathDelimiter;
    addMathText(document, delimiter.equations.add(), 'z');
    addMathText(document, math.mathParagraph.maths.add(), '=');

    let nArray: OfficeMathNArray = math.mathParagraph.maths
        .add()
        .functions.add(MathFunctionType.NArray) as OfficeMathNArray;
    nArray.nArrayCharacter = '∫';
    addMathText(document, nArray.subscript, '0');
    addMathText(document, nArray.superscript, '∞');

    let script: OfficeMathScript = addMathScript(
        nArray.equation,
        MathScriptType.Superscript
    );
    addMathText(document, script.equation, 't');
    addMathText(document, script.script, 'z-1');

    script = addMathScript(nArray.equation, MathScriptType.Superscript);
    addMathText(document, script.equation, 'e');
    addMathText(document, script.script, '-t');
    addMathText(document, nArray.equation, 'dt');

    addMathText(document, math.mathParagraph.maths.add(), '=');

    const fraction: OfficeMathFraction = math.mathParagraph.maths
        .add()
        .functions.add(MathFunctionType.Fraction) as OfficeMathFraction;
    script = addMathScript(fraction.numerator, MathScriptType.Superscript);
    addMathText(document, script.equation, 'e');
    addMathText(document, script.script, '-γz');
    addMathText(document, fraction.denominator, 'z');

    nArray = math.mathParagraph.maths
        .add()
        .functions.add(MathFunctionType.NArray) as OfficeMathNArray;
    nArray.nArrayCharacter = '∏';
    addMathText(document, nArray.subscript, 'k=1');
    addMathText(document, nArray.superscript, '∞');

    script = addMathScript(nArray.equation, MathScriptType.Superscript);
    delimiter = script.equation.functions.add(
        MathFunctionType.Delimiter
    ) as OfficeMathDelimiter;
    const argument: OfficeMath = delimiter.equations.add();
    addMathText(document, argument, '1+');
    const productFraction: OfficeMathFraction = argument.functions.add(
        MathFunctionType.Fraction
    ) as OfficeMathFraction;
    addMathText(document, productFraction.numerator, 'z');
    addMathText(document, productFraction.denominator, 'k');
    addMathText(document, script.script, '-1');

    script = addMathScript(nArray.equation, MathScriptType.Superscript);
    addMathText(document, script.equation, 'e');
    addMathText(document, script.script, 'z/k');

    addMathText(document, math.mathParagraph.maths.add(), ',');
    run = addMathText(document, math.mathParagraph.maths.add(), '  ');
    run.mathFormat.style = MathStyleType.Regular;
    addMathText(document, math.mathParagraph.maths.add(), 'γ');
    addMathText(document, math.mathParagraph.maths.add(), '≈0.577216');
}

/** Adds subscript values to one row of the triple-product matrix. */
function addMatrixRowValues(
    document: any,
    row: OfficeMathMatrixRow,
    text: string
): void {
    const subscripts: string[] = ['x', 'y', 'z'];
    for (let index: number = 0; index < 3; index++) {
        const cell: OfficeMath = row.arguments.getItem(index);
        const script: OfficeMathScript = addMathScript(
            cell,
            MathScriptType.Subscript
        );
        addMathText(document, script.equation, text);
        addMathText(document, script.script, subscripts[index]);
    }
}

(window as any).default = (): void => {
    loadCultureFiles();
    const button: Button = new Button();
    button.appendTo('#wordCreateEquationBtn');
    button.element.onclick = (): void => {
        generate()
            .catch((err: Error) => { console.error('Generate DOCX failed:', err); });
    };
};
