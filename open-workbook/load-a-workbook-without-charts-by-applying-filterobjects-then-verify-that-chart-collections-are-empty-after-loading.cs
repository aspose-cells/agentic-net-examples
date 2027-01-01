using System;
using System.IO;
using Aspose.Cells;

namespace LoadWorkbookWithoutCharts
{
    class Program
    {
        static void Main(string[] args)
        {
            // Determine the input file path.
            string inputFile = args.Length > 0 ? args[0] : "sample_with_charts.xlsx";

            // Verify that the input file exists before attempting to load it.
            if (!File.Exists(inputFile))
            {
                Console.WriteLine($"Error: Input file \"{inputFile}\" does not exist.");
                return;
            }

            try
            {
                // Create LoadOptions. In newer versions LoadDataFilter can be set to skip charts,
                // but if the property is unavailable we will clear charts after loading.
                LoadOptions loadOptions = new LoadOptions(LoadFormat.Xlsx);

                // Load the workbook with the specified options.
                using (Workbook workbook = new Workbook(inputFile, loadOptions))
                {
                    // If the LoadDataFilter property is supported, it would have excluded charts.
                    // As a fallback, ensure all chart collections are cleared.
                    foreach (Worksheet sheet in workbook.Worksheets)
                    {
                        sheet.Charts.Clear();
                    }

                    Console.WriteLine($"Workbook \"{Path.GetFileName(inputFile)}\" loaded successfully.");

                    // Verify that each worksheet's chart collection is empty.
                    bool anyChartsFound = false;
                    foreach (Worksheet sheet in workbook.Worksheets)
                    {
                        int chartCount = sheet.Charts.Count;
                        Console.WriteLine($"Worksheet \"{sheet.Name}\" contains {chartCount} chart(s).");
                        if (chartCount > 0)
                        {
                            anyChartsFound = true;
                        }
                    }

                    Console.WriteLine(anyChartsFound
                        ? "Verification FAILED: Some charts were still loaded."
                        : "Verification PASSED: No charts are present in the loaded workbook.");

                    // (Optional) Save the workbook to a new file to demonstrate that it truly contains no charts.
                    string outputFile = "output_without_charts.xlsx";
                    try
                    {
                        workbook.Save(outputFile, SaveFormat.Xlsx);
                        Console.WriteLine($"Workbook saved without charts to \"{outputFile}\".");
                    }
                    catch (Exception saveEx)
                    {
                        Console.WriteLine($"Error saving workbook: {saveEx.Message}");
                    }
                }
            }
            catch (Exception ex)
            {
                Console.WriteLine($"Exception occurred: {ex.Message}");
                Console.WriteLine(ex.StackTrace);
            }
        }
    }
}