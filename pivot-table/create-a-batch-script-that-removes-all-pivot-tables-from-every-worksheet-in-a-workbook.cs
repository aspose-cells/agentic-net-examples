// Title: C# program to delete every pivot table from all worksheets in an Excel workbook using Aspose.Cells
// Common Searches: asp.net remove all pivot tables from an Excel file using Aspose.Cells | c# script to iterate worksheets and delete pivot tables with Aspose.Cells API | how to bulk delete pivot tables in a workbook with Aspose.Cells for .NET | remove pivot tables from each sheet programmatically in C# Aspose.Cells | asp.net core delete pivot tables from Excel workbook using PivotTableCollection
// Tags: Aspose.Cells delete pivot tables C# | PivotTableCollection RemoveAt loop | remove all pivot tables from workbook | iterate worksheets Aspose.Cells | save modified Excel file Aspose.Cells

using System;
using System.IO;
using Aspose.Cells;
using Aspose.Cells.Pivot; // Required for PivotTableCollection

namespace RemoveAllPivotTables
{
    // Loads an Excel workbook, iterates through each worksheet, removes every pivot table via PivotTableCollection.RemoveAt, and saves the modified workbook to the specified output path.
    class Program
    {
        static void Main(string[] args)
        {
            try
            {
                // Validate arguments
                if (args.Length < 1 || args.Length > 2)
                {
                    Console.WriteLine("Invalid arguments.");
                    Console.WriteLine("Usage: RemoveAllPivotTables.exe <inputWorkbookPath> [outputWorkbookPath]");
                    return;
                }

                string inputPath = args[0];
                string outputPath = args.Length == 2 ? args[1] : inputPath;

                // Verify that the input file exists
                if (!File.Exists(inputPath))
                {
                    Console.WriteLine($"Error: Input file \"{inputPath}\" does not exist.");
                    return;
                }

                // Load the workbook
                Workbook workbook = new Workbook(inputPath);
                Console.WriteLine($"Loaded workbook \"{inputPath}\" successfully.");

                // Iterate through each worksheet and remove all pivot tables
                foreach (Worksheet sheet in workbook.Worksheets)
                {
                    PivotTableCollection pivots = sheet.PivotTables;
                    int pivotCount = pivots.Count;

                    if (pivotCount == 0)
                    {
                        Console.WriteLine($"Worksheet \"{sheet.Name}\" contains no pivot tables.");
                        continue;
                    }

                    Console.WriteLine($"Worksheet \"{sheet.Name}\" has {pivotCount} pivot table(s). Removing...");

                    // Remove pivot tables starting from the last index to avoid re-indexing issues
                    for (int i = pivotCount - 1; i >= 0; i--)
                    {
                        pivots.RemoveAt(i);
                    }

                    Console.WriteLine($"All pivot tables removed from worksheet \"{sheet.Name}\".");
                }

                // Save the modified workbook
                workbook.Save(outputPath);
                Console.WriteLine($"Workbook saved to \"{outputPath}\".");
            }
            catch (Exception ex)
            {
                Console.WriteLine("An unexpected error occurred:");
                Console.WriteLine(ex.Message);
                Console.WriteLine(ex.StackTrace);
            }
        }
    }
}
