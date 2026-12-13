// Title: Load a large XLSX workbook with low‑memory usage using Aspose.Cells MemorySetting.MemoryPreference in C#
// Common Searches: c# aspose.cells load large xlsx with low memory setting | how to enable low‑memory mode when opening a massive Excel file using Aspose.Cells | reduce RAM consumption while loading big XLSX files in C# with Aspose.Cells | example of MemorySetting.MemoryPreference for loading huge workbooks in C# | Aspose.Cells LoadOptions configuration for low‑memory Excel processing
// Tags: Aspose.Cells LoadOptions low‑memory mode | MemorySetting.MemoryPreference XLSX loading | load large Excel workbook reduced RAM | C# low memory Excel processing Aspose.Cells | optimize memory usage opening massive XLSX

using System;
using System.IO;
using Aspose.Cells;

namespace MemoryPreferenceDemo
{
    // The sample program validates the input file path, configures LoadOptions with MemorySetting set to MemoryPreference to activate low‑memory mode, loads the specified large XLSX workbook, outputs worksheet count and cell A1 value, saves the workbook to a new file, and handles any exceptions.
    class Program
    {
        static void Main(string[] args)
        {
            // Validate input arguments
            if (args.Length == 0)
            {
                Console.WriteLine("Usage: MemoryPreferenceDemo <path-to-large-xlsx>");
                return;
            }

            string inputPath = args[0];

            if (!File.Exists(inputPath))
            {
                Console.WriteLine($"Error: The file \"{inputPath}\" does not exist.");
                return;
            }

            // Output path (same directory, with suffix)
            string outputPath = Path.Combine(
                Path.GetDirectoryName(inputPath) ?? Directory.GetCurrentDirectory(),
                Path.GetFileNameWithoutExtension(inputPath) + "_processed.xlsx");

            try
            {
                // ------------------------------------------------------------
                // Step 1: Prepare LoadOptions with MemoryPreference setting.
                // ------------------------------------------------------------
                LoadOptions loadOptions = new LoadOptions(LoadFormat.Xlsx)
                {
                    // Reduce memory usage by preferring low‑memory mode.
                    // This setting is taken into account while loading the workbook.
                    MemorySetting = MemorySetting.MemoryPreference
                };

                Console.WriteLine("Loading workbook with MemoryPreference (low‑memory) mode...");

                // ------------------------------------------------------------
                // Step 2: Load the massive workbook using the configured options.
                // ------------------------------------------------------------
                Workbook workbook = new Workbook(inputPath, loadOptions);

                Console.WriteLine($"Workbook loaded successfully. Worksheets count: {workbook.Worksheets.Count}");

                // ------------------------------------------------------------
                // (Optional) Perform a lightweight operation to prove the workbook works.
                // ------------------------------------------------------------
                Worksheet firstSheet = workbook.Worksheets[0];
                Cell cellA1 = firstSheet.Cells["A1"];
                Console.WriteLine($"First sheet, cell A1 value: {cellA1.StringValue}");

                // ------------------------------------------------------------
                // Step 3: Save the workbook (or a subset) to a new file.
                // ------------------------------------------------------------
                // Here we simply save the whole workbook to demonstrate that the
                // low‑memory mode does not prevent saving.
                workbook.Save(outputPath, SaveFormat.Xlsx);
                Console.WriteLine($"Workbook saved to \"{outputPath}\".");
            }
            catch (Exception ex)
            {
                // Report any errors without swallowing them.
                Console.WriteLine("An error occurred while processing the workbook:");
                Console.WriteLine(ex.Message);
                Console.WriteLine(ex.StackTrace);
            }
        }
    }
}
