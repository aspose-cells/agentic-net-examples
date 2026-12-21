// Title: How to freeze TODAY() formulas by replacing them with a static DATE value using Aspose.Cells for .NET (C#)
// Common Searches: C# replace TODAY() function with a fixed DATE in an Excel file using Aspose.Cells | freeze dynamic TODAY() formulas in a workbook with Aspose.Cells .NET | case‑insensitive formula substitution for TODAY() in Aspose.Cells C# | update all worksheets to use DATE(2023,1,1) instead of TODAY() with Aspose.Cells | recalculate workbook after modifying formulas in Aspose.Cells C#
// Tags: replace TODAY() formula with DATE using Aspose.Cells | static date substitution in Excel formulas C# | case‑insensitive formula replace Aspose.Cells | recalculate workbook after formula modification Aspose.Cells | iterate worksheets and cells Aspose.Cells C# | freeze dynamic Excel dates with Aspose.Cells

using System;
using System.IO;
using Aspose.Cells;

// The example loads an Excel workbook with Aspose.Cells, scans every worksheet and cell for formulas containing TODAY(), replaces each occurrence with the static fragment DATE(2023,1,1) using a case‑insensitive replace, recalculates all formulas to evaluate the new dates, and saves the updated file.
class Program
{
    /// <param name="inputPath">Path to the source Excel file.</param>
    /// <param name="outputPath">Path where the modified Excel file will be saved.</param>
    static void ReplaceTodayFunction(string inputPath, string outputPath)
    {
        if (!File.Exists(inputPath))
        {
            Console.WriteLine($"Error: Input file \"{inputPath}\" does not exist.");
            return;
        }

        // Load the workbook
        Workbook workbook;
        try
        {
            workbook = new Workbook(inputPath);
        }
        catch (Exception ex)
        {
            Console.WriteLine($"Error loading workbook: {ex.Message}");
            return;
        }

        // Define the static date string to substitute for TODAY()
        // Using DATE(year, month, day) ensures the result is a proper Excel date value.
        const string staticDateFormulaFragment = "DATE(2023,1,1)";

        // Iterate through all worksheets
        foreach (Worksheet sheet in workbook.Worksheets)
        {
            Cells cells = sheet.Cells;

            // Iterate through all cells that contain formulas
            foreach (Cell cell in cells)
            {
                if (cell.IsFormula)
                {
                    string originalFormula = cell.Formula;

                    // Check for TODAY() in a case‑insensitive manner
                    if (originalFormula.IndexOf("TODAY()", StringComparison.OrdinalIgnoreCase) >= 0)
                    {
                        // Replace all occurrences of TODAY() with the static date fragment
                        string newFormula = ReplaceTodayInFormula(originalFormula, staticDateFormulaFragment);

                        // Apply the new formula
                        cell.Formula = newFormula;
                        Console.WriteLine($"Updated formula in sheet \"{sheet.Name}\" cell {cell.Name}:");
                        Console.WriteLine($"  Old: {originalFormula}");
                        Console.WriteLine($"  New: {newFormula}");
                    }
                }
            }
        }

        // Recalculate all formulas so that the new static dates are evaluated
        try
        {
            workbook.CalculateFormula();
        }
        catch (Exception ex)
        {
            Console.WriteLine($"Error during formula calculation: {ex.Message}");
        }

        // Save the modified workbook
        try
        {
            workbook.Save(outputPath);
            Console.WriteLine($"Workbook saved successfully to \"{outputPath}\".");
        }
        catch (Exception ex)
        {
            Console.WriteLine($"Error saving workbook: {ex.Message}");
        }
    }

    /// <summary>
    /// Replaces every occurrence of TODAY() (case‑insensitive) in the supplied formula
    /// with the provided static date fragment.
    /// </summary>
    /// <param name="formula">Original formula string.</param>
    /// <param name="staticDateFragment">Fragment to replace TODAY() with (e.g., DATE(2023,1,1)).</param>
    /// <returns>Formula with TODAY() replaced.</returns>
    static string ReplaceTodayInFormula(string formula, string staticDateFragment)
    {
        // Simple replace using case‑insensitive comparison
        // Since String.Replace does not support case‑insensitivity directly,
        // we perform a manual replace.
        int index = 0;
        while ((index = formula.IndexOf("TODAY()", index, StringComparison.OrdinalIgnoreCase)) >= 0)
        {
            formula = formula.Substring(0, index) + staticDateFragment + formula.Substring(index + "TODAY()".Length);
            index += staticDateFragment.Length;
        }
        return formula;
    }

    static void Main(string[] args)
    {
        // Expect two arguments: input file path and output file path.
        if (args.Length != 2)
        {
            Console.WriteLine("Usage: Program.exe <input.xlsx> <output.xlsx>");
            return;
        }

        string inputPath = args[0];
        string outputPath = args[1];

        ReplaceTodayFunction(inputPath, outputPath);
    }
}
