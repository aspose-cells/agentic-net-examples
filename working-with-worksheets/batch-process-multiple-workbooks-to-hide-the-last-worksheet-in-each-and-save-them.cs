using System;
using System.IO;
using Aspose.Cells;

class Program
{
    static void Main(string[] args)
    {
        // Validate arguments
        if (args.Length < 1 || args.Length > 2)
        {
            Console.WriteLine("Usage: Program <inputFolder> [outputFolder]");
            return;
        }

        string inputFolder = args[0];
        string outputFolder = args.Length == 2 ? args[1] : Path.Combine(inputFolder, "Processed");

        if (!Directory.Exists(inputFolder))
        {
            Console.WriteLine($"Error: Input folder \"{inputFolder}\" does not exist.");
            return;
        }

        // Ensure output folder exists
        Directory.CreateDirectory(outputFolder);

        // Supported Excel extensions
        string[] extensions = new[] { ".xlsx", ".xls", ".xlsm", ".xlsb", ".ods", ".csv" };

        // Process each workbook file
        foreach (string filePath in Directory.EnumerateFiles(inputFolder, "*.*", SearchOption.TopDirectoryOnly))
        {
            if (Array.IndexOf(extensions, Path.GetExtension(filePath).ToLowerInvariant()) < 0)
                continue; // Skip unsupported files

            try
            {
                Console.WriteLine($"Processing \"{Path.GetFileName(filePath)}\"...");

                // Load the workbook
                Workbook workbook = new Workbook(filePath);

                // Ensure there is at least one worksheet
                if (workbook.Worksheets.Count == 0)
                {
                    Console.WriteLine("  Skipped: Workbook contains no worksheets.");
                    continue;
                }

                // Hide the last worksheet
                int lastIndex = workbook.Worksheets.Count - 1;
                Worksheet lastSheet = workbook.Worksheets[lastIndex];
                // Two ways to hide: set IsVisible to false or set Visibility to Hidden
                // Using the most explicit API:
                lastSheet.IsVisible = false; // hides the sheet

                // Prepare output file path
                string outputFileName = Path.GetFileNameWithoutExtension(filePath) + "_hidden" + Path.GetExtension(filePath);
                string outputPath = Path.Combine(outputFolder, outputFileName);

                // Save the modified workbook
                workbook.Save(outputPath);
                Console.WriteLine($"  Saved hidden workbook as \"{outputFileName}\".");
            }
            catch (Exception ex)
            {
                Console.WriteLine($"  Error processing \"{Path.GetFileName(filePath)}\": {ex.Message}");
            }
        }

        Console.WriteLine("Batch processing completed.");
    }
}