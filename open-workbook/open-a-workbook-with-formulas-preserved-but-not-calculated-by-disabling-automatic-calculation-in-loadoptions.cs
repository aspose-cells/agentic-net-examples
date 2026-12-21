// Title: Load an Excel workbook in C# with Aspose.Cells while preserving formulas and preventing automatic calculation
// Common Searches: C# Aspose.Cells load workbook without evaluating formulas | How to open an XLSX file with formulas unchanged using LoadOptions | Prevent formula calculation when loading Excel with Aspose.Cells .NET | Aspose.Cells LoadOptions example to keep formulas intact on load | Read Excel file in C# and preserve cell formulas using Aspose.Cells
// Tags: Aspose.Cells LoadOptions preserve formulas | load Excel workbook without formula evaluation C# | disable automatic calculation Aspose.Cells | read XLSX file with unchanged formulas .NET | Aspose.Cells workbook loading options | prevent formula recalculation on workbook open

using System;
using System.IO;
using Aspose.Cells;

namespace AsposeCellsLoadOptionsDemo
{
    // Demonstrates how to create a LoadOptions object for XLSX files, load a workbook with Aspose.Cells so that formulas remain unevaluated, inspect a cell's formula and stored value, and save the workbook preserving all original formulas.
    class Program
    {
        static void Main(string[] args)
        {
            // Path to the input workbook (replace with your actual file)
            string inputPath = "input.xlsx";

            // Path to the output workbook to verify that formulas are unchanged
            string outputPath = "output_preserved_formulas.xlsx";

            // Verify that the input file exists
            if (!File.Exists(inputPath))
            {
                Console.WriteLine($"Error: Input file \"{inputPath}\" does not exist.");
                return;
            }

            try
            {
                // -----------------------------------------------------------------
                // 1. Create LoadOptions. By default Aspose.Cells does NOT evaluate
                //    formulas during load, so the original formulas are preserved.
                // -----------------------------------------------------------------
                LoadOptions loadOptions = new LoadOptions(LoadFormat.Xlsx);

                // -----------------------------------------------------------------
                // 2. Load the workbook with the configured LoadOptions.
                // -----------------------------------------------------------------
                Workbook workbook = new Workbook(inputPath, loadOptions);

                // -----------------------------------------------------------------
                // 3. Demonstrate that formulas are preserved and not calculated.
                // -----------------------------------------------------------------
                Worksheet sheet = workbook.Worksheets[0];
                Cells cells = sheet.Cells;

                // Example: inspect cell B2 (adjust as needed for your file).
                Cell formulaCell = cells["B2"];

                Console.WriteLine("=== Formula Preservation Check ===");
                Console.WriteLine($"Cell Address : {formulaCell.Name}");
                Console.WriteLine($"Formula      : {formulaCell.Formula}");
                Console.WriteLine($"Stored Value : {formulaCell.Value}");

                // -----------------------------------------------------------------
                // 4. Save the workbook to a new file (optional – demonstrates that
                //    the workbook can be saved without triggering calculation).
                // -----------------------------------------------------------------
                workbook.Save(outputPath, SaveFormat.Xlsx);
                Console.WriteLine($"\nWorkbook saved to \"{outputPath}\" with formulas untouched.");
            }
            catch (Exception ex)
            {
                Console.WriteLine("An exception occurred while processing the workbook:");
                Console.WriteLine(ex.Message);
            }
        }
    }
}
