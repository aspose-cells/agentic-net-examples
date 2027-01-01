using System;
using System.IO;
using Aspose.Cells;

namespace ResetWorksheetTabIds
{
    class Program
    {
        static void Main(string[] args)
        {
            // Determine input and output file paths
            string inputPath;
            string outputPath;

            if (args.Length >= 1)
            {
                inputPath = args[0];
                outputPath = args.Length >= 2 ? args[1] : Path.Combine(Path.GetDirectoryName(inputPath) ?? "", "output" + Path.GetExtension(inputPath));
            }
            else
            {
                Console.WriteLine("Usage: ResetWorksheetTabIds <inputFilePath> [outputFilePath]");
                Console.WriteLine("No arguments supplied. Attempting to use default file 'input.xlsx' in the current directory.");
                inputPath = Path.Combine(Directory.GetCurrentDirectory(), "input.xlsx");
                outputPath = Path.Combine(Directory.GetCurrentDirectory(), "output.xlsx");
            }

            // Validate input file existence
            if (!File.Exists(inputPath))
            {
                Console.Error.WriteLine($"Error: Input file not found at '{inputPath}'.");
                return;
            }

            try
            {
                // Load the workbook
                Workbook workbook = new Workbook(inputPath);
                WorksheetCollection sheets = workbook.Worksheets;

                Console.WriteLine($"Workbook loaded. Contains {sheets.Count} worksheet(s).");

                // Reset TabId for each worksheet sequentially starting from 1
                for (int i = 0; i < sheets.Count; i++)
                {
                    Worksheet sheet = sheets[i];
                    int newTabId = i + 1;
                    sheet.TabId = newTabId;
                    Console.WriteLine($"Worksheet '{sheet.Name}' assigned TabId = {newTabId}");
                }

                // Save the modified workbook
                workbook.Save(outputPath);
                Console.WriteLine($"Workbook saved with updated TabIds to '{outputPath}'.");
            }
            catch (Exception ex)
            {
                Console.Error.WriteLine("An unexpected error occurred:");
                Console.Error.WriteLine(ex.Message);
                Console.Error.WriteLine(ex.StackTrace);
            }
        }
    }
}