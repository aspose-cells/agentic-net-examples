// Title: Convert Excel formulas in column H to MathML and write the markup to column I using Aspose.Cells for .NET
// Common Searches: C# Aspose.Cells generate MathML from cell formulas | How to export Excel formula as MathML using Aspose.Cells .NET | Write MathML output to the adjacent column in an Excel file with Aspose.Cells | Create off‑sheet equation shape to obtain MathML in Aspose.Cells | Convert worksheet formulas to MathML programmatically in C#
// Tags: Aspose.Cells formula to MathML conversion | C# generate MathML from Excel worksheet | off‑sheet equation shape for MathML extraction | store MathML in neighboring Excel column | process formulas with Aspose.Cells API

using System;
using Aspose.Cells;
using Aspose.Cells.Drawing.Equations;

namespace MathMLGenerator
{
    // The C# program loads a workbook, iterates over each used row of the first worksheet, and for every formula found in column H it creates an off‑sheet equation shape, inserts the formula as a text run, converts the equation node to MathML, and writes the resulting MathML string into the adjacent cell in column I. Errors are captured in the same target cell, and the modified workbook is saved to the specified output path.
    class Program
    {
        static void Main(string[] args)
        {
            // Validate arguments
            if (args.Length < 2)
            {
                Console.WriteLine("Usage: MathMLGenerator <input.xlsx> <output.xlsx>");
                return;
            }

            string inputPath = args[0];
            string outputPath = args[1];

            // Load the workbook
            Workbook workbook;
            try
            {
                workbook = new Workbook(inputPath);
            }
            catch (Exception ex)
            {
                Console.WriteLine($"Failed to load workbook \"{inputPath}\": {ex.Message}");
                return;
            }

            // Assume we work with the first worksheet
            Worksheet worksheet = workbook.Worksheets[0];
            Cells cells = worksheet.Cells;

            // Determine the used range to limit iteration
            int maxRow = cells.MaxDataRow;
            // Column H is the 8th column (zero‑based index 7)
            const int formulaColumnIndex = 7;
            // Adjacent column I (index 8) will hold the MathML
            const int mathmlColumnIndex = 8;

            // Iterate through each row in the used range
            for (int row = 0; row <= maxRow; row++)
            {
                Cell formulaCell = cells[row, formulaColumnIndex];
                if (formulaCell == null)
                    continue;

                // Check if the cell actually contains a formula
                string formula = formulaCell.Formula;
                if (string.IsNullOrEmpty(formula))
                    continue; // No formula, skip

                try
                {
                    // Create a temporary equation shape (off‑sheet so it does not affect layout)
                    // Width and height are arbitrary small values because we only need the EquationNode.
                    var shape = worksheet.Shapes.AddEquation(0, 0, 1, 1, 1, 1);
                    // Get the root equation node (paragraph)
                    EquationNode equationRoot = shape.GetEquationParagraph();

                    // Clear any existing children (should be empty for a new shape)
                    equationRoot.RemoveAllChildren();

                    // Add a single text run containing the formula string.
                    // This will produce MathML that represents the literal text of the formula.
                    var textNode = equationRoot.AddChild(EquationNodeType.Text) as TextRunEquationNode;
                    if (textNode != null)
                    {
                        textNode.Text = formula;
                    }

                    // Convert the equation node to MathML
                    string mathML = equationRoot.ToMathML();

                    // Store the MathML in the adjacent cell (column I)
                    Cell targetCell = cells[row, mathmlColumnIndex];
                    targetCell.PutValue(mathML);
                }
                catch (Exception ex)
                {
                    Console.WriteLine($"Error processing formula at {formulaCell.Name}: {ex.Message}");
                    // Optionally store the error message in the adjacent cell
                    cells[row, mathmlColumnIndex].PutValue($"Error: {ex.Message}");
                }
            }

            // Save the modified workbook
            try
            {
                workbook.Save(outputPath);
                Console.WriteLine($"Processing complete. Output saved to \"{outputPath}\".");
            }
            catch (Exception ex)
            {
                Console.WriteLine($"Failed to save workbook \"{outputPath}\": {ex.Message}");
            }
        }
    }
}
