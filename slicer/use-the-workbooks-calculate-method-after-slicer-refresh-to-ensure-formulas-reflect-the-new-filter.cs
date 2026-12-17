// Title: Refresh Excel slicers and recalculate all formulas using Aspose.Cells for .NET (C#)
// Common Searches: Aspose.Cells C# refresh slicer and recalculate workbook formulas | How to programmatically refresh slicers before calling Workbook.CalculateFormula | C# code to update pivot table slicer filters and recalc formulas with Aspose.Cells | Apply slicer changes and trigger formula recalculation in an Excel file using Aspose.Cells | Refresh worksheet slicers then run CalculateFormula in Aspose.Cells .NET
// Tags: slicer.Refresh method Aspose.Cells | Workbook.CalculateFormula after slicer update | programmatic slicer refresh linked pivot tables | recalculate Excel formulas via Aspose.Cells API | automate slicer filtering in .NET Excel processing

using System;
using System.IO;
using Aspose.Cells;
using Aspose.Cells.Slicers;   // Required for Slicer class

namespace SlicerRefreshAndRecalculate
{
    // The example loads an Excel workbook, iterates over slicers on the first worksheet to refresh their state, invokes Workbook.CalculateFormula to update all dependent formulas, and saves the modified file.
    class Program
    {
        static void Main(string[] args)
        {
            const string inputPath = "input.xlsx";
            const string outputPath = "output.xlsx";

            // Verify that the input file exists before attempting to load it.
            if (!File.Exists(inputPath))
            {
                Console.WriteLine($"Error: Input file not found at '{inputPath}'.");
                return;
            }

            try
            {
                // Load the workbook.
                Workbook workbook = new Workbook(inputPath);

                // Assume slicers are placed on the first worksheet.
                Worksheet worksheet = workbook.Worksheets[0];

                // Check for slicers on the worksheet.
                if (worksheet.Slicers.Count == 0)
                {
                    Console.WriteLine("No slicers were found on the first worksheet.");
                }
                else
                {
                    // Refresh each slicer to apply its current filter.
                    foreach (Slicer slicer in worksheet.Slicers)
                    {
                        slicer.Refresh();   // Updates slicer state and linked PivotTables.
                        Console.WriteLine($"Slicer '{slicer.Name}' refreshed.");
                    }
                }

                // Recalculate all formulas after slicer refresh.
                workbook.CalculateFormula();
                Console.WriteLine("All formulas have been recalculated.");

                // Save the updated workbook.
                workbook.Save(outputPath, SaveFormat.Xlsx);
                Console.WriteLine($"Workbook saved successfully to '{outputPath}'.");
            }
            catch (Exception ex)
            {
                Console.WriteLine($"An exception occurred: {ex.Message}");
                Console.WriteLine(ex.StackTrace);
            }
        }
    }
}
