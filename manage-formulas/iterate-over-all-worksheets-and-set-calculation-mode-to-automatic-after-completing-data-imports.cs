// Title: Set workbook calculation mode to Automatic after importing data into all worksheets using Aspose.Cells for .NET (C#)
// Common Searches: C# Aspose.Cells set calculation mode to Automatic after populating worksheets | How to loop through each worksheet and enable automatic formula calculation in Aspose.Cells | Aspose.Cells .NET change workbook formula calculation mode after data import | Programmatically set CalcModeType.Automatic for a workbook using Aspose.Cells | Force formula recalculation and save workbook with automatic mode in C#
// Tags: Aspose.Cells automatic calculation mode | iterate worksheets set calculation mode C# | Workbook.Settings.FormulaSettings.CalculationMode usage | force formula recalculation Aspose.Cells .NET | save workbook after setting calculation mode C#

using System;
using System.IO;
using Aspose.Cells;

namespace AsposeCellsCalculationModeDemo
{
    // The example loads a workbook, writes sample headers, data rows, and a SUM formula to every worksheet, then switches the workbook's FormulaSettings.CalculationMode to Automatic, optionally forces a calculation, and saves the updated file as XLSX.
    class Program
    {
        static void Main(string[] args)
        {
            if (args.Length < 2)
            {
                Console.WriteLine("Usage: AsposeCellsCalculationModeDemo <inputWorkbookPath> <outputWorkbookPath>");
                return;
            }

            string inputPath = args[0];
            string outputPath = args[1];

            if (!File.Exists(inputPath))
            {
                Console.WriteLine($"Error: Input file \"{inputPath}\" does not exist.");
                return;
            }

            try
            {
                // Load the workbook. Aspose.Cells automatically detects the format.
                Workbook workbook = new Workbook(inputPath);

                Console.WriteLine($"Loaded workbook \"{inputPath}\" with {workbook.Worksheets.Count} worksheet(s).");

                // ------------------------------------------------------------
                // Simulate data import for each worksheet.
                // In a real scenario you would read external data sources
                // (CSV, database, etc.) and populate the cells accordingly.
                // Here we simply write a sample formula to each sheet.
                // ------------------------------------------------------------
                foreach (Worksheet sheet in workbook.Worksheets)
                {
                    // Example: write a header and a simple SUM formula.
                    Cells cells = sheet.Cells;

                    // Header
                    cells["A1"].PutValue("Item");
                    cells["B1"].PutValue("Quantity");

                    // Sample data rows
                    cells["A2"].PutValue("Apple");
                    cells["B2"].PutValue(10);
                    cells["A3"].PutValue("Orange");
                    cells["B3"].PutValue(20);
                    cells["A4"].PutValue("Banana");
                    cells["B4"].PutValue(15);

                    // Formula to calculate total quantity
                    cells["A5"].PutValue("Total");
                    cells["B5"].Formula = "=SUM(B2:B4)";

                    Console.WriteLine($"Data imported into worksheet \"{sheet.Name}\".");
                }

                // ------------------------------------------------------------
                // After all data imports are finished, set the calculation mode
                // to Automatic for the entire workbook.
                // ------------------------------------------------------------
                workbook.Settings.FormulaSettings.CalculationMode = CalcModeType.Automatic;
                Console.WriteLine("Workbook calculation mode set to Automatic.");

                // Optionally force a calculation now (not required for Automatic mode,
                // but useful to verify that formulas evaluate correctly before saving).
                workbook.CalculateFormula();
                Console.WriteLine("Workbook formulas calculated.");

                // Save the modified workbook.
                workbook.Save(outputPath, SaveFormat.Xlsx);
                Console.WriteLine($"Workbook saved to \"{outputPath}\".");
            }
            catch (Exception ex)
            {
                // Do not hide failures – output full exception details.
                Console.WriteLine("An error occurred while processing the workbook:");
                Console.WriteLine(ex.ToString());
            }
        }
    }
}
