// Title: C# code to load an Excel workbook, switch formula calculation to Manual, and save with Aspose.Cells
// Common Searches: how to change Excel calculation mode to manual using Aspose.Cells in C# | load an existing .xlsx file and disable automatic formula recalculation with Aspose.Cells | save workbook after setting CalcModeType.Manual in Aspose.Cells .NET | Aspose.Cells example for setting manual calculation mode via Workbook.Settings.FormulaSettings | command line program to load, set manual calculation, and save Excel file with Aspose.Cells
// Tags: Aspose.Cells workbook calculation mode configuration | Aspose.Cells load workbook from file | Aspose.Cells save workbook after settings update | Aspose.Cells formula settings API | Aspose.Cells CalcModeType.Manual example

using System;
using Aspose.Cells;

// This C# console example demonstrates how to load an Excel workbook using Aspose.Cells, change the formula calculation mode to Manual via Workbook.Settings.FormulaSettings, and save the modified workbook to a new file, with basic command‑line argument handling and error checking.
class Program
{
    static void Main(string[] args)
    {
        // Expect at least the input file path. Optional second argument is the output path.
        if (args.Length == 0)
        {
            Console.WriteLine("Usage: Program <inputFilePath> [outputFilePath]");
            return;
        }

        string inputPath = args[0];
        string outputPath = args.Length > 1
            ? args[1]
            : System.IO.Path.Combine(
                System.IO.Path.GetDirectoryName(inputPath) ?? "",
                "ManualCalc_" + System.IO.Path.GetFileName(inputPath));

        if (!System.IO.File.Exists(inputPath))
        {
            Console.WriteLine($"Error: The file \"{inputPath}\" does not exist.");
            return;
        }

        try
        {
            // Load the workbook from the specified file.
            Workbook workbook = new Workbook(inputPath);

            // Set the calculation mode to Manual.
            workbook.Settings.FormulaSettings.CalculationMode = CalcModeType.Manual;

            // Save the workbook to the output location.
            workbook.Save(outputPath);

            Console.WriteLine($"Workbook saved successfully with Manual calculation mode to \"{outputPath}\".");
        }
        catch (Exception ex)
        {
            Console.WriteLine($"An exception occurred: {ex.Message}");
        }
    }
}
