// Title: Delete Excel pivot tables whose names start with "Temp_" using Aspose.Cells for .NET (C#)
// Common Searches: C# code to remove pivot tables that have a "Temp_" prefix from an Excel workbook with Aspose.Cells | Aspose.Cells .NET delete pivot tables by name pattern in each worksheet | Programmatically filter and delete temporary pivot tables in Excel using Aspose.Cells | Remove all pivot tables starting with Temp_ from a workbook using C# Aspose.Cells API | How to iterate worksheets and delete specific pivot tables in Aspose.Cells for .NET
// Tags: Aspose.Cells delete pivot tables by prefix | C# remove pivot tables Temp_ naming convention | iterate worksheet pivot collections Aspose.Cells | filter pivot tables by name pattern .NET | save workbook after pivot table removal Aspose.Cells

using System;
using System.IO;
using Aspose.Cells;
using Aspose.Cells.Pivot;

namespace DeleteTempPivotTables
{
    // The example loads an Excel workbook (creating a new file if the input is missing), loops through each worksheet, and removes any pivot tables whose names begin with the "Temp_" prefix before saving the updated workbook to the specified output file.
    class Program
    {
        static void Main(string[] args)
        {
            // Determine input and output file paths.
            string inputPath = args.Length > 0 ? args[0] : "InputWorkbook.xlsx";
            string outputPath = args.Length > 1 ? args[1] : "OutputWorkbook.xlsx";

            try
            {
                // Ensure the input file exists; create an empty workbook if it does not.
                if (!File.Exists(inputPath))
                {
                    Console.WriteLine($"Input file '{inputPath}' not found. Creating a new empty workbook.");
                    new Workbook().Save(inputPath, SaveFormat.Xlsx);
                }

                // Load the workbook.
                Workbook workbook = new Workbook(inputPath);

                // Iterate through all worksheets.
                foreach (Worksheet worksheet in workbook.Worksheets)
                {
                    // Access pivot tables collection.
                    PivotTableCollection pivotTables = worksheet.PivotTables;

                    // Remove pivot tables whose names start with "Temp_".
                    for (int i = pivotTables.Count - 1; i >= 0; i--)
                    {
                        PivotTable pivot = pivotTables[i];
                        if (!string.IsNullOrEmpty(pivot.Name) &&
                            pivot.Name.StartsWith("Temp_", StringComparison.OrdinalIgnoreCase))
                        {
                            Console.WriteLine($"Removing pivot table '{pivot.Name}' from worksheet '{worksheet.Name}'.");
                            pivotTables.RemoveAt(i);
                        }
                    }
                }

                // Save the modified workbook.
                workbook.Save(outputPath, SaveFormat.Xlsx);
                Console.WriteLine($"Workbook saved successfully to '{outputPath}'.");
            }
            catch (Exception ex)
            {
                Console.WriteLine("An error occurred while processing the workbook:");
                Console.WriteLine(ex.Message);
            }
        }
    }
}
