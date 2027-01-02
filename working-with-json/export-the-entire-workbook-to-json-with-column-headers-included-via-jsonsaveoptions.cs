using System;
using System.IO;
using Aspose.Cells;

namespace ExportWorkbookToJson
{
    class Program
    {
        static void Main(string[] args)
        {
            // Determine input and output file paths.
            // If arguments are provided, use them; otherwise use default sample files.
            string inputPath = args.Length > 0 ? args[0] : "SampleWorkbook.xlsx";
            string outputPath = args.Length > 1 ? args[1] : "WorkbookExport.json";

            // Verify that the input file exists.
            if (!File.Exists(inputPath))
            {
                Console.WriteLine($"Error: Input file \"{inputPath}\" does not exist.");
                return;
            }

            // Ensure the output directory exists.
            try
            {
                string outputDir = Path.GetDirectoryName(Path.GetFullPath(outputPath));
                if (!string.IsNullOrEmpty(outputDir) && !Directory.Exists(outputDir))
                {
                    Directory.CreateDirectory(outputDir);
                }
            }
            catch (Exception dirEx)
            {
                Console.WriteLine($"Failed to prepare output directory: {dirEx.Message}");
                return;
            }

            try
            {
                // Load the workbook.
                using (Workbook workbook = new Workbook(inputPath))
                {
                    // Configure JSON save options.
                    JsonSaveOptions jsonOptions = new JsonSaveOptions();
                    // Note: ExportColumnHeaders property is not available in this version.
                    // The default behavior includes column headers.

                    // Save the entire workbook to a JSON file.
                    workbook.Save(outputPath, jsonOptions);
                }

                Console.WriteLine("Workbook successfully exported to JSON:");
                Console.WriteLine($"  Input  : {Path.GetFullPath(inputPath)}");
                Console.WriteLine($"  Output : {Path.GetFullPath(outputPath)}");
            }
            catch (Exception ex)
            {
                Console.WriteLine("An error occurred during the export process:");
                Console.WriteLine(ex.Message);
            }
        }
    }
}