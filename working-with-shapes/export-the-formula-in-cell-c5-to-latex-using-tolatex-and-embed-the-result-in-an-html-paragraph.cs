using System;
using System.IO;
using Aspose.Cells;
using Aspose.Cells.Drawing.Equations;

namespace ExportFormulaToLaTeX
{
    class Program
    {
        static void Main(string[] args)
        {
            // Path to the input workbook (change as needed)
            string inputPath = "input.xlsx";
            // Path to the output HTML file
            string htmlOutputPath = "formula_latex.html";

            try
            {
                // Load the workbook; if the file does not exist, create a demo workbook
                Workbook workbook;
                if (File.Exists(inputPath))
                {
                    workbook = new Workbook(inputPath);
                }
                else
                {
                    // Create a demo workbook with a formula in C5
                    workbook = new Workbook();
                    Worksheet wsDemo = workbook.Worksheets[0];
                    wsDemo.Name = "Demo";
                    // Example formula: sum of A1:A4
                    wsDemo.Cells["A1"].PutValue(10);
                    wsDemo.Cells["A2"].PutValue(20);
                    wsDemo.Cells["A3"].PutValue(30);
                    wsDemo.Cells["A4"].PutValue(40);
                    wsDemo.Cells["C5"].Formula = "=SUM(A1:A4)";
                    // Save the demo workbook for reference
                    workbook.Save(inputPath);
                }

                // Access the first worksheet (or change index/name as required)
                Worksheet worksheet = workbook.Worksheets[0];

                // Retrieve the formula from cell C5
                Cell targetCell = worksheet.Cells["C5"];
                string formula = targetCell.Formula;

                if (string.IsNullOrEmpty(formula))
                {
                    Console.WriteLine("Cell C5 does not contain a formula.");
                    return;
                }

                // Create an equation shape to hold the formula as an equation node
                // Parameters: upper left row, upper left column, width, height, offsetX, offsetY
                // Using simple dimensions; adjust as needed.
                var equationShape = worksheet.Shapes.AddEquation(0, 0, 300, 50, 0, 0);

                // Get the root equation node (paragraph)
                EquationNode rootNode = equationShape.GetEquationParagraph();

                // Add a text node containing the formula string (without the leading '=')
                string formulaWithoutEquals = formula.StartsWith("=") ? formula.Substring(1) : formula;
                var textNode = rootNode.AddChild(EquationNodeType.Text) as TextRunEquationNode;
                if (textNode == null)
                {
                    Console.WriteLine("Failed to create a text node for the equation.");
                    return;
                }
                textNode.Text = formulaWithoutEquals;

                // Convert the equation node to LaTeX
                string latexExpression = rootNode.ToLaTeX();

                // Build the HTML paragraph
                string htmlParagraph = $"<p>{System.Net.WebUtility.HtmlEncode(latexExpression)}</p>";

                // Write the HTML to a file
                File.WriteAllText(htmlOutputPath, htmlParagraph);
                Console.WriteLine($"LaTeX expression exported to HTML file: {htmlOutputPath}");
                Console.WriteLine($"LaTeX: {latexExpression}");

                // Optionally, save the workbook with the added equation shape
                string outputWorkbookPath = "output_with_equation.xlsx";
                workbook.Save(outputWorkbookPath);
                Console.WriteLine($"Workbook saved with equation shape: {outputWorkbookPath}");
            }
            catch (Exception ex)
            {
                Console.WriteLine($"Error: {ex.Message}");
            }
        }
    }
}