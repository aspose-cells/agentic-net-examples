using System;
using System.IO;
using Aspose.Cells;

namespace WorkbookToCsv
{
    class Program
    {
        static void Main(string[] args)
        {
            // Validate arguments
            if (args.Length < 1 || args.Length > 2)
            {
                Console.WriteLine("Usage: WorkbookToCsv <inputWorkbookPath> [outputCsvPath]");
                return;
            }

            string inputPath = args[0];
            string outputPath = args.Length == 2 ? args[1] : Path.ChangeExtension(inputPath, ".csv");

            // Verify input file exists
            if (!File.Exists(inputPath))
            {
                Console.WriteLine($"Error: Input file \"{inputPath}\" does not exist.");
                return;
            }

            // Ensure output directory exists
            string outputDir = Path.GetDirectoryName(outputPath);
            if (!string.IsNullOrEmpty(outputDir) && !Directory.Exists(outputDir))
            {
                Directory.CreateDirectory(outputDir);
            }

            try
            {
                // Load the source workbook
                Workbook sourceWorkbook = new Workbook(inputPath);

                // Create a new workbook and copy the source into it
                Workbook csvWorkbook = new Workbook();
                csvWorkbook.Copy(sourceWorkbook);

                // Remove all comments from every worksheet to keep CSV clean
                foreach (Worksheet ws in csvWorkbook.Worksheets)
                {
                    ws.Comments.Clear();
                }

                // Configure CSV save options
                TxtSaveOptions saveOptions = new TxtSaveOptions(SaveFormat.Csv)
                {
                    Separator = ',',                     // Use comma as delimiter
                    Encoding = System.Text.Encoding.UTF8,
                    ExportAllSheets = false              // Export only the active sheet
                };

                // Save as CSV
                csvWorkbook.Save(outputPath, saveOptions);

                Console.WriteLine("Workbook successfully converted to CSV:");
                Console.WriteLine($"  Input : {inputPath}");
                Console.WriteLine($"  Output: {outputPath}");
            }
            catch (Exception ex)
            {
                Console.WriteLine("An error occurred during conversion:");
                Console.WriteLine(ex.Message);
                Console.WriteLine(ex.StackTrace);
            }
        }
    }
}