import { writeFile } from "node:fs/promises";
import { Document, Packer, Paragraph } from "docx";
import { Math as DocxMath, MathRun } from "docx/math";

const document = new Document({
  sections: [{
    children: [
      new Paragraph({ children: [new DocxMath({ children: [new MathRun("Iₚ = 1,2 · Iуст") ] })] }),
      new Paragraph({ children: [new DocxMath({ children: [new MathRun("U = √(3) · I · Z") ] })] }),
    ],
  }],
});
await writeFile("math-regression.docx", await Packer.toBuffer(document));
console.log("Generated math-regression.docx");
