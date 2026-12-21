// Title: Convert Excel cell D10 formula to a MathML string using Aspose.Cells in C#
// Common Searches: C# Aspose.Cells convert worksheet formula to MathML | How to get MathML markup from an Excel formula with Aspose.Cells .NET | Aspose.Cells ToMathML example for equation shape in C# | Store MathML representation of a cell formula in a string variable | Convert SUM(A1:A5) formula to MathML using Aspose.Cells API
// Tags: Aspose.Cells ToMathML conversion | C# extract Excel formula to MathML | Equation shape MathML generation Aspose.Cells | Workbook cell formula MathML output | Aspose.Cells .NET MathML markup

using System;
using Aspose.Cells;
using Aspose.Cells.Drawing.Equations;

namespace AsposeCellsFormulaToMathML
{
    // The sample creates or loads an Excel workbook, ensures cell D10 contains a formula, extracts the formula text, adds it to an equation shape, converts the equation paragraph to MathML with the ToMathML() method, stores the resulting MathML markup in a string variable, writes both the original formula and its MathML representation to the worksheet, saves the file, and prints the MathML to the console.
    class Program
    {
        static void Main(string[] args)
        {
            // Path to the input workbook (if you have an existing file, set the path accordingly)
            // For demonstration, we will create a new workbook and set a formula in D10.
            string inputPath = "input.xlsx";
            string outputPath = "FormulaToMathMLDemo.xlsx";

            Workbook workbook = null;

            // Try to load an existing workbook; if it fails, create a new one.
            if (System.IO.File.Exists(inputPath))
            {
                try
                {
                    workbook = new Workbook(inputPath);
                    Console.WriteLine($"Loaded workbook from \"{inputPath}\".");
                }
                catch (Exception ex)
                {
                    Console.WriteLine($"Failed to load workbook \"{inputPath}\": {ex.Message}");
                    Console.WriteLine("Creating a new workbook instead.");
                }
            }

            if (workbook == null)
            {
                workbook = new Workbook();
                Console.WriteLine("Created a new workbook.");
            }

            // Access the first worksheet
            Worksheet worksheet = workbook.Worksheets[0];

            // Ensure there is a formula in cell D10.
            // If the cell already contains a formula, we keep it; otherwise we set a sample formula.
            Cell targetCell = worksheet.Cells["D10"];
            if (string.IsNullOrEmpty(targetCell.Formula))
            {
                // Example formula: sum of A1:A5
                targetCell.Formula = "=SUM(A1:A5)";
                Console.WriteLine("Set sample formula \"=SUM(A1:A5)\" in cell D10.");
            }
            else
            {
                Console.WriteLine($"Cell D10 already contains formula \"{targetCell.Formula}\".");
            }

            // Retrieve the formula string (without the leading '=')
            string formulaText = targetCell.Formula.StartsWith("=") ? targetCell.Formula.Substring(1) : targetCell.Formula;

            // Create an equation shape to hold the formula as an equation.
            // Parameters: upper left row, upper left column, width, height, (optional) offset values.
            // Using arbitrary size values; they do not affect the MathML conversion.
            var equationShape = worksheet.Shapes.AddEquation(0, 0, 300, 100, 300, 100);
            var equationParagraph = equationShape.GetEquationParagraph();

            // Add a text node containing the formula text.
            var textNode = equationParagraph.AddChild(EquationNodeType.Text) as TextRunEquationNode;
            if (textNode == null)
            {
                Console.WriteLine("Failed to create a text node for the equation.");
                return;
            }
            textNode.Text = formulaText;

            // Convert the equation to MathML.
            string mathML;
            try
            {
                mathML = equationParagraph.ToMathML();
                Console.WriteLine("Successfully converted formula to MathML.");
            }
            catch (Exception ex)
            {
                Console.WriteLine($"Error during MathML conversion: {ex.Message}");
                return;
            }

            // Store the MathML markup in a string variable (already done) and optionally write it to a cell.
            worksheet.Cells["A1"].PutValue("Original Formula:");
            worksheet.Cells["B1"].PutValue(targetCell.Formula);
            worksheet.Cells["A2"].PutValue("MathML Representation:");
            worksheet.Cells["B2"].PutValue(mathML);

            // Auto-fit columns for better visibility.
            worksheet.AutoFitColumns();

            // Save the workbook.
            try
            {
                workbook.Save(outputPath);
                Console.WriteLine($"Workbook saved to \"{outputPath}\".");
            }
            catch (Exception ex)
            {
                Console.WriteLine($"Failed to save workbook: {ex.Message}");
            }

            // Output the MathML to console for verification.
            Console.WriteLine("\n--- MathML Output ---");
            Console.WriteLine(mathML);
        }
    }
}
