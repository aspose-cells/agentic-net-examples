// Title: Enable MemoryPreference in Aspose.Cells LoadOptions to prevent OutOfMemoryException when loading a massive XLSX workbook (C#)
// Common Searches: C# Aspose.Cells load large XLSX workbook with MemorySetting.MemoryPreference | How to avoid OutOfMemoryException using LoadOptions MemoryPreference in Aspose.Cells | Set MemorySetting to MemoryPreference for big Excel files in Aspose.Cells C# example | Memory‑efficient loading of massive workbook with Aspose.Cells LoadOptions | Aspose.Cells performance tips for loading huge spreadsheets in C#
// Tags: LoadOptions MemoryPreference setting | large workbook loading Aspose.Cells | OutOfMemoryException mitigation Aspose.Cells | memory‑optimized Excel import C# | Aspose.Cells performance tuning for big files

using System;
using System.IO;
using Aspose.Cells;

namespace EnableMemoryPreferencesDemo
{
    // Demonstrates creating a LoadOptions object with MemorySetting set to MemoryPreference, loading a large XLSX workbook using this option, displaying workbook details, saving a copy, and handling OutOfMemoryException and other errors.
    class Program
    {
        static void Main(string[] args)
        {
            // Determine the path of the workbook to load.
            // If a command‑line argument is supplied, use it; otherwise use a default placeholder.
            string workbookPath = args.Length > 0 ? args[0] : "largeWorkbook.xlsx";

            if (!File.Exists(workbookPath))
            {
                Console.WriteLine($"Error: The file \"{workbookPath}\" does not exist.");
                return;
            }

            try
            {
                // Create LoadOptions and enable MemoryPreferences to reduce memory pressure.
                LoadOptions loadOptions = new LoadOptions
                {
                    // MemoryPreference tells Aspose.Cells to use a more memory‑efficient loading strategy.
                    MemorySetting = MemorySetting.MemoryPreference
                };

                Console.WriteLine("Loading workbook with MemoryPreferences enabled...");
                // Load the workbook using the configured LoadOptions.
                Workbook workbook = new Workbook(workbookPath, loadOptions);

                // Basic information to confirm successful load.
                Console.WriteLine($"Workbook loaded successfully.");
                Console.WriteLine($"File: {workbookPath}");
                Console.WriteLine($"Number of worksheets: {workbook.Worksheets.Count}");
                Console.WriteLine($"File format: {workbook.FileFormat}");
                Console.WriteLine($"Memory setting used: {loadOptions.MemorySetting}");

                // Optionally, save a copy to verify that the workbook can still be saved after loading.
                string outputPath = Path.Combine(
                    Path.GetDirectoryName(workbookPath) ?? Directory.GetCurrentDirectory(),
                    Path.GetFileNameWithoutExtension(workbookPath) + "_copy.xlsx");

                workbook.Save(outputPath, SaveFormat.Xlsx);
                Console.WriteLine($"Workbook saved as copy to: {outputPath}");
            }
            catch (OutOfMemoryException oomEx)
            {
                Console.WriteLine("OutOfMemoryException caught while loading the workbook:");
                Console.WriteLine(oomEx.Message);
                Console.WriteLine("Consider increasing system memory or using a smaller workbook.");
            }
            catch (Exception ex)
            {
                Console.WriteLine("An unexpected error occurred:");
                Console.WriteLine(ex.GetType().FullName);
                Console.WriteLine(ex.Message);
                Console.WriteLine(ex.StackTrace);
            }
        }
    }
}
