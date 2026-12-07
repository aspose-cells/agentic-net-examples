// Title: Add a leading ‘=’ to Excel formula strings before assigning them to cells with Aspose.Cells in C#
// Common Searches: c# prepend equal sign to Excel formula before using Aspose.Cells | Aspose.Cells formula parsing error when formula string lacks leading = | how to programmatically ensure Excel formulas start with = in Aspose.Cells .NET | set cell formula safely with Aspose.Cells by adding missing = sign | validate and correct raw formula strings for Aspose.Cells workbook
// Tags: prepend equal sign to cell formula Aspose.Cells | validate Excel formula string C# Aspose.Cells | prevent formula parsing errors Aspose.Cells | set cell formula safely Aspose.Cells .NET | calculate workbook after formula assignment Aspose.Cells

using System;
using Aspose.Cells;

namespace FormulaDemo
{
    // The example creates a workbook, writes numeric data, and iterates over raw formula strings. A helper method ensures each formula begins with an '=' before assigning it to cells, preventing parsing errors. After setting the formulas, the workbook is calculated, results are displayed, and the file is saved as 'FormulaDemo.xlsx'.
    class Program
    {
        static void Main(string[] args)
        {
            try
            {
                // Create a new workbook and get the first worksheet
                Workbook workbook = new Workbook();
                Worksheet sheet = workbook.Worksheets[0];

                // Populate some sample numeric data
                sheet.Cells["A1"].PutValue(5);
                sheet.Cells["A2"].PutValue(10);

                // Array of raw formula strings (some missing the leading '=')
                string[] rawFormulas = { "A1+A2", "=A1*A2", "SUM(A1:A2)" };

                // Write each formula into column B, ensuring it starts with '='
                for (int i = 0; i < rawFormulas.Length; i++)
                {
                    string safeFormula = EnsureFormulaStartsWithEqual(rawFormulas[i]);

                    // Set the formula into cell B(i+1)
                    Cell targetCell = sheet.Cells[i, 1]; // Column B (zero‑based index)
                    targetCell.Formula = safeFormula;

                    Console.WriteLine($"Cell {targetCell.Name} set to formula \"{targetCell.Formula}\" (original input: \"{rawFormulas[i]}\")");
                }

                // Calculate all formulas in the workbook
                workbook.CalculateFormula();

                // Output the calculated results
                for (int i = 0; i < rawFormulas.Length; i++)
                {
                    Cell resultCell = sheet.Cells[i, 1];
                    Console.WriteLine($"Result in {resultCell.Name}: {resultCell.Value}");
                }

                // Save the workbook to disk
                string outputPath = "FormulaDemo.xlsx";
                workbook.Save(outputPath);
                Console.WriteLine($"Workbook successfully saved to \"{outputPath}\".");
            }
            catch (Exception ex)
            {
                Console.WriteLine($"Error: {ex.Message}");
            }
        }

        static string EnsureFormulaStartsWithEqual(string formula)
        {
            if (string.IsNullOrWhiteSpace(formula))
                return formula;

            string trimmed = formula.TrimStart();
            return trimmed.StartsWith("=") ? trimmed : "=" + trimmed;
        }
    }
}
