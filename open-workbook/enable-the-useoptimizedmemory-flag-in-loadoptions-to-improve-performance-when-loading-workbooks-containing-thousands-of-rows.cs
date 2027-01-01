// Title: Load large Excel workbook with optimized memory using Aspose.Cells LoadOptions MemorySetting in C#
// Common Searches: c# how to load an Excel file with thousands of rows using Aspose.Cells without high memory usage | set MemorySetting.MemoryPreference in Aspose.Cells LoadOptions to improve workbook loading performance | Aspose.Cells C# load options for reducing memory consumption when opening large .xlsx files | example of using LoadOptions MemorySetting to enable optimized memory in Aspose.Cells | load large .xlsx in C# with Aspose.Cells and minimize RAM usage
// Tags: LoadOptions MemorySetting.MemoryPreference | optimized memory loading Aspose.Cells | large workbook low memory C# | load large xlsx with reduced RAM Aspose.Cells | memory optimization for high row count Excel

using System;
using System.IO;
using Aspose.Cells;

namespace AsposeCellsOptimizedMemoryDemo
{
    // This C# example demonstrates configuring Aspose.Cells LoadOptions with MemorySetting set to MemoryPreference to load a large .xlsx workbook using minimal RAM, access the first worksheet, count used rows, recalculate formulas, and save the workbook.
    class Program
    {
        static void Main(string[] args)
        {
            // Path to the Excel file to be loaded.
            string inputFile = "input.xlsx";

            // Verify that the input file exists before attempting to load it.
            if (!File.Exists(inputFile))
            {
                Console.Error.WriteLine($"Error: The file \"{inputFile}\" was not found.");
                return;
            }

            try
            {
                // Configure LoadOptions to reduce memory consumption.
                LoadOptions loadOptions = new LoadOptions
                {
                    // In newer Aspose.Cells versions, UseOptimizedMemory is replaced by MemorySetting.
                    MemorySetting = MemorySetting.MemoryPreference
                };

                // Load the workbook with the specified options.
                Workbook workbook = new Workbook(inputFile, loadOptions);

                // Access the first worksheet.
                Worksheet sheet = workbook.Worksheets[0];

                // Determine the number of used rows (MaxDataRow is zero‑based).
                int usedRows = sheet.Cells.MaxDataRow + 1;

                Console.WriteLine($"Workbook \"{inputFile}\" loaded successfully with optimized memory settings.");
                Console.WriteLine($"First worksheet name: {sheet.Name}");
                Console.WriteLine($"Number of used rows: {usedRows}");

                // Recalculate all formulas to ensure the workbook is functional.
                workbook.CalculateFormula();

                // Save a copy to demonstrate that the workbook can still be saved after loading.
                string outputFile = "output_optimized.xlsx";
                workbook.Save(outputFile, SaveFormat.Xlsx);
                Console.WriteLine($"Workbook saved to \"{outputFile}\".");
            }
            catch (Exception ex)
            {
                // Output detailed error information.
                Console.Error.WriteLine("An exception occurred while processing the workbook:");
                Console.Error.WriteLine(ex.Message);
                Console.Error.WriteLine(ex.StackTrace);
            }
        }
    }
}
