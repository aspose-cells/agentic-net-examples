// Title: Refresh the first pivot table in an Excel workbook using Aspose.Cells for .NET (C#) with default LoadOptions
// Common Searches: c# asp.net refresh first pivot table after loading workbook with Aspose.Cells | how to open an Excel file with default LoadOptions and refresh its pivot cache using Aspose.Cells | Aspose.Cells .NET example to recalculate pivot table data programmatically | load workbook with default options and update pivot tables in the first worksheet using C# | refresh pivot table data and recalculate after modifying source data with Aspose.Cells
// Tags: Aspose.Cells default LoadOptions workbook loading | Aspose.Cells pivot cache refresh method | Aspose.Cells calculate pivot data operation | Aspose.Cells first worksheet pivot handling

using System;
using System.IO;
using Aspose.Cells;
using Aspose.Cells.Pivot;

namespace RefreshFirstPivotTable
{
    // The sample checks for the input XLSX file, loads it into an Aspose.Cells Workbook using default LoadOptions, verifies that the first worksheet contains a pivot table, refreshes the pivot cache and recalculates the pivot table, and then saves the updated workbook as a new XLSX file.
    class Program
    {
        static void Main(string[] args)
        {
            const string inputPath = "input.xlsx";
            const string outputPath = "output.xlsx";

            try
            {
                // Verify that the input file exists to avoid FileNotFoundException
                if (!File.Exists(inputPath))
                {
                    Console.WriteLine($"Input file \"{inputPath}\" not found.");
                    return;
                }

                // Load the workbook with default LoadOptions
                LoadOptions loadOptions = new LoadOptions();
                Workbook workbook = new Workbook(inputPath, loadOptions);
                Console.WriteLine($"Workbook \"{inputPath}\" loaded successfully.");

                // Ensure the workbook contains at least one worksheet
                if (workbook.Worksheets.Count == 0)
                {
                    Console.WriteLine("The workbook does not contain any worksheets.");
                    return;
                }

                Worksheet sheet = workbook.Worksheets[0];

                // Ensure the first worksheet has at least one pivot table
                if (sheet.PivotTables.Count == 0)
                {
                    Console.WriteLine("The first worksheet does not contain any pivot tables.");
                    return;
                }

                // Get the first pivot table
                PivotTable pivot = sheet.PivotTables[0];
                Console.WriteLine($"Found pivot table \"{pivot.Name}\". Refreshing...");

                // Refresh the pivot cache and recalculate the pivot table
                pivot.RefreshData();
                pivot.CalculateData();

                Console.WriteLine("Pivot table refreshed and recalculated successfully.");

                // Save the updated workbook
                workbook.Save(outputPath, SaveFormat.Xlsx);
                Console.WriteLine($"Workbook saved as \"{outputPath}\".");
            }
            catch (Exception ex)
            {
                Console.WriteLine("An error occurred:");
                Console.WriteLine(ex.Message);
                Console.WriteLine(ex.StackTrace);
            }
        }
    }
}
