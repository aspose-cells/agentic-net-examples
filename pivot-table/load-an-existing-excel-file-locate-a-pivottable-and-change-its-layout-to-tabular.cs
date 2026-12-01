// Title: How to change a PivotTable to Tabular layout in an existing Excel file using Aspose.Cells for .NET (C#)
// Common Searches: aspnet cells set pivot table layout to tabular programmatically | c# load excel workbook and convert pivot table to tabular form using Aspose | how to refresh pivot data after changing layout with Aspose.Cells | find first pivot table in workbook and change its display mode to tabular in C# | Aspose.Cells ShowInTabularForm example for existing Excel file
// Tags: aspocells pivot showintabularform | c# change pivot layout to tabular | aspocells refresh pivot data | load excel workbook modify pivot | excel pivot table tabular form c#

using System;
using System.IO;
using Aspose.Cells;
using Aspose.Cells.Pivot;

namespace PivotTableLayoutChanger
{
    // The C# program validates input paths, loads an Excel workbook with Aspose.Cells, locates the first PivotTable, switches its layout to Tabular form via ShowInTabularForm(), refreshes and recalculates the pivot data, and saves the updated workbook, handling any errors that occur.
    class Program
    {
        static void Main(string[] args)
        {
            // Validate input arguments
            if (args.Length < 2)
            {
                Console.WriteLine("Usage: PivotTableLayoutChanger <input_excel_path> <output_excel_path>");
                return;
            }

            string inputPath = args[0];
            string outputPath = args[1];

            // Verify that the input file exists
            if (!File.Exists(inputPath))
            {
                Console.WriteLine($"Error: The file \"{inputPath}\" does not exist.");
                return;
            }

            try
            {
                // Load the workbook
                Workbook workbook = new Workbook(inputPath);
                bool pivotFound = false;

                // Iterate through all worksheets to find the first PivotTable
                foreach (Worksheet sheet in workbook.Worksheets)
                {
                    PivotTableCollection pivots = sheet.PivotTables;
                    if (pivots != null && pivots.Count > 0)
                    {
                        // Use the first PivotTable in this worksheet
                        PivotTable pivot = pivots[0];
                        Console.WriteLine($"Found PivotTable \"{pivot.Name}\" in worksheet \"{sheet.Name}\".");

                        // Change layout to Tabular form
                        pivot.ShowInTabularForm();
                        Console.WriteLine("PivotTable layout changed to Tabular form.");

                        // Refresh and recalculate the pivot data
                        pivot.RefreshData();
                        pivot.CalculateData();
                        Console.WriteLine("PivotTable data refreshed and calculated.");

                        pivotFound = true;
                        break; // Stop after handling the first PivotTable
                    }
                }

                if (!pivotFound)
                {
                    Console.WriteLine("No PivotTable was found in the workbook.");
                    return;
                }

                // Save the modified workbook
                workbook.Save(outputPath);
                Console.WriteLine($"Workbook saved successfully to \"{outputPath}\".");
            }
            catch (Exception ex)
            {
                Console.WriteLine("An error occurred while processing the workbook:");
                Console.WriteLine(ex.Message);
                Console.WriteLine(ex.StackTrace);
            }
        }
    }
}
