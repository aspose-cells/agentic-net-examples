using System;
using System.IO;
using Aspose.Cells;

namespace LoadFirstWorksheetOnly
{
    class Program
    {
        static int Main(string[] args)
        {
            // Input and output file paths can be supplied via command‑line arguments.
            // If not provided, default file names are used (ensure the input file exists in the working directory).
            string inputPath = args.Length > 0 ? args[0] : "largeWorkbook.xlsx";
            string outputPath = args.Length > 1 ? args[1] : "firstSheetOnly.xlsx";

            if (!File.Exists(inputPath))
            {
                Console.Error.WriteLine($"Error: Input file \"{inputPath}\" does not exist.");
                return 1;
            }

            try
            {
                // Configure load options. LoadAllWorksheets is not available in the current API version,
                // so we rely on loading the workbook and then discarding extra sheets.
                LoadOptions loadOptions = new LoadOptions(LoadFormat.Xlsx)
                {
                    MemorySetting = MemorySetting.MemoryPreference
                };

                // Load the workbook with the specified options.
                Workbook workbook = new Workbook(inputPath, loadOptions);

                // Verify that at least one worksheet is present.
                Console.WriteLine($"Worksheets loaded: {workbook.Worksheets.Count}");
                if (workbook.Worksheets.Count == 0)
                {
                    Console.Error.WriteLine("Error: No worksheets were loaded.");
                    return 2;
                }

                Worksheet firstSheet = workbook.Worksheets[0];
                Console.WriteLine($"First worksheet name: {firstSheet.Name}");

                // Display a few cell values from the first sheet as a sanity check.
                Console.WriteLine("Sample cell values from the first worksheet:");
                for (int row = 0; row < Math.Min(5, firstSheet.Cells.MaxDataRow + 1); row++)
                {
                    for (int col = 0; col < Math.Min(5, firstSheet.Cells.MaxDataColumn + 1); col++)
                    {
                        Cell cell = firstSheet.Cells[row, col];
                        string value = cell.Value?.ToString() ?? string.Empty;
                        Console.Write($"{value}\t");
                    }
                    Console.WriteLine();
                }

                // Remove any additional worksheets, keeping only the first one.
                while (workbook.Worksheets.Count > 1)
                {
                    workbook.Worksheets.RemoveAt(1);
                }

                // Save the workbook containing only the first worksheet.
                workbook.Save(outputPath, SaveFormat.Xlsx);
                Console.WriteLine($"Workbook saved successfully to \"{outputPath}\" containing only the first worksheet.");

                return 0;
            }
            catch (Exception ex)
            {
                Console.Error.WriteLine($"Exception occurred: {ex.Message}");
                Console.Error.WriteLine(ex.StackTrace);
                return 3;
            }
        }
    }
}