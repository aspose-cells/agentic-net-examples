// Title: Load an Excel workbook with Aspose.Cells for .NET, remove all chart objects, verify no charts remain, and save the cleaned file
// Common Searches: Aspose.Cells .NET load workbook and delete all charts | C# remove chart objects from Excel file using Aspose.Cells | Verify worksheets contain zero charts after loading with Aspose.Cells | Save Excel workbook without charts using Aspose.Cells in C# | How to clear the Charts collection of a worksheet in Aspose.Cells
// Tags: load workbook Aspose.Cells C# | clear worksheet charts Aspose.Cells | verify zero charts Excel Aspose.Cells | save workbook without charts Aspose.Cells | chart removal verification Aspose.Cells .NET

using System;
using System.IO;
using Aspose.Cells;

namespace LoadWorkbookWithoutCharts
{
    // The example loads an XLSX file with Aspose.Cells, iterates through each worksheet to clear its Charts collection, checks that no charts remain, reports the verification result, and saves the workbook to a new file, handling missing files and runtime exceptions.
    class Program
    {
        static void Main(string[] args)
        {
            // Input and output file paths
            string inputPath = "input.xlsx";
            string outputPath = "output_without_charts.xlsx";

            // Verify that the input file exists
            if (!File.Exists(inputPath))
            {
                Console.WriteLine($"Error: Input file \"{inputPath}\" does not exist.");
                return;
            }

            try
            {
                // Load the workbook (charts will be removed after loading)
                Workbook workbook = new Workbook(inputPath);

                // Remove all chart objects from each worksheet
                foreach (Worksheet sheet in workbook.Worksheets)
                {
                    try
                    {
                        sheet.Charts.Clear();
                    }
                    catch (Exception ex)
                    {
                        Console.WriteLine($"Warning: Could not clear charts on sheet \"{sheet.Name}\": {ex.Message}");
                    }
                }

                // Verify that each worksheet now contains zero charts
                bool anyChartsFound = false;
                foreach (Worksheet sheet in workbook.Worksheets)
                {
                    int chartCount = sheet.Charts.Count;
                    if (chartCount > 0)
                    {
                        anyChartsFound = true;
                        Console.WriteLine($"Worksheet \"{sheet.Name}\" still contains {chartCount} chart(s).");
                    }
                }

                if (!anyChartsFound)
                {
                    Console.WriteLine("Verification passed: No charts are present in any worksheet.");
                }
                else
                {
                    Console.WriteLine("Verification failed: Some worksheets still contain charts.");
                }

                // Save the workbook to a new file to persist the filtered state
                workbook.Save(outputPath, SaveFormat.Xlsx);
                Console.WriteLine($"Workbook saved without charts to \"{outputPath}\".");
            }
            catch (Exception ex)
            {
                Console.WriteLine("An exception occurred while processing the workbook:");
                Console.WriteLine(ex.Message);
            }
        }
    }
}
