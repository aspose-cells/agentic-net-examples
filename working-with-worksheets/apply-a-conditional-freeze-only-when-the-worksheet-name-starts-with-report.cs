using System;
using System.IO;
using Aspose.Cells;

namespace ConditionalFreezeDemo
{
    class Program
    {
        static void Main(string[] args)
        {
            // Validate input arguments
            if (args.Length < 1)
            {
                Console.WriteLine("Usage: ConditionalFreezeDemo <inputWorkbookPath> [outputWorkbookPath]");
                return;
            }

            string inputPath = args[0];
            string outputPath = args.Length > 1
                ? args[1]
                : Path.Combine(
                    Path.GetDirectoryName(inputPath) ?? Directory.GetCurrentDirectory(),
                    Path.GetFileNameWithoutExtension(inputPath) + "_frozen" + Path.GetExtension(inputPath));

            // Ensure the input file exists before attempting to load it
            if (!File.Exists(inputPath))
            {
                Console.WriteLine($"Error: Input file \"{inputPath}\" does not exist.");
                return;
            }

            try
            {
                // Load the workbook
                Workbook workbook = new Workbook(inputPath);

                // Iterate through all worksheets
                foreach (Worksheet sheet in workbook.Worksheets)
                {
                    // Apply freeze only if worksheet name starts with "Report"
                    if (sheet.Name.StartsWith("Report", StringComparison.OrdinalIgnoreCase))
                    {
                        // Freeze the first row (row index 1) and no columns.
                        // Parameters: row, column, freezedRows, freezedColumns
                        sheet.FreezePanes(1, 0, 1, 0);
                        Console.WriteLine($"Applied freeze panes to worksheet \"{sheet.Name}\".");
                    }
                    else
                    {
                        Console.WriteLine($"Skipped worksheet \"{sheet.Name}\" (does not start with \"Report\").");
                    }
                }

                // Save the modified workbook
                workbook.Save(outputPath);
                Console.WriteLine($"Workbook saved to \"{outputPath}\".");
            }
            catch (Exception ex)
            {
                Console.WriteLine("An error occurred while processing the workbook:");
                Console.WriteLine(ex.Message);
            }
        }
    }
}