// Title: Convert an Excel workbook to separate UTF-8 CSV files with evaluated formulas using Aspose.Cells for .NET
// Common Searches: Aspose.Cells C# export each worksheet to CSV after calculating formulas | How to save Excel sheets as CSV with formula results using Aspose.Cells .NET | C# batch convert workbook to multiple CSV files preserving calculated values Aspose.Cells | Generate CSV files from Excel workbook with safe sheet names using Aspose.Cells | Export Excel worksheets to UTF-8 comma‑separated CSV in .NET with formula evaluation
// Tags: calculate formulas Aspose.Cells workbook | save worksheet as CSV TxtSaveOptions | export multiple worksheets to CSV .NET | sanitize sheet name for file system | UTF-8 comma-separated CSV export Aspose.Cells

using System;
using System.IO;
using System.Text;
using Aspose.Cells;

namespace WorkbookToCsvExport
{
    // The C# program validates input and output paths, loads an Excel workbook with Aspose.Cells, forces formula calculation, then iterates through all worksheets. For each sheet it sanitizes the name, sets the sheet as active, and saves it as an individual UTF-8 comma‑separated CSV file using TxtSaveOptions, handling errors for missing files, directory creation, and per‑sheet export failures.
    class Program
    {
        static void Main(string[] args)
        {
            // Validate arguments
            if (args.Length != 2)
            {
                Console.WriteLine("Usage: WorkbookToCsvExport <inputWorkbookPath> <outputDirectory>");
                return;
            }

            string inputWorkbookPath = args[0];
            string outputDirectory = args[1];

            // Verify input file exists
            if (!File.Exists(inputWorkbookPath))
            {
                Console.WriteLine($"Error: Input workbook not found at '{inputWorkbookPath}'.");
                return;
            }

            // Verify (or create) output directory
            try
            {
                if (!Directory.Exists(outputDirectory))
                {
                    Directory.CreateDirectory(outputDirectory);
                }
            }
            catch (Exception ex)
            {
                Console.WriteLine($"Error: Unable to create or access output directory '{outputDirectory}'. Details: {ex.Message}");
                return;
            }

            try
            {
                // Load the workbook
                Workbook workbook = new Workbook(inputWorkbookPath);

                // Ensure all formulas are calculated so that their results are stored as values
                workbook.CalculateFormula();

                // Iterate through each worksheet and save it as an individual CSV file
                for (int i = 0; i < workbook.Worksheets.Count; i++)
                {
                    try
                    {
                        Worksheet sheet = workbook.Worksheets[i];
                        workbook.Worksheets.ActiveSheetIndex = i; // Make this sheet active

                        string safeSheetName = GetSafeFileName(sheet.Name);
                        string csvFilePath = Path.Combine(outputDirectory, $"{safeSheetName}.csv");

                        // Save the active worksheet to CSV (UTF‑8, comma separator)
                        TxtSaveOptions saveOptions = new TxtSaveOptions
                        {
                            Separator = ',',
                            Encoding = Encoding.UTF8
                        };
                        workbook.Save(csvFilePath, saveOptions);

                        Console.WriteLine($"Worksheet '{sheet.Name}' exported to '{csvFilePath}'.");
                    }
                    catch (Exception exSheet)
                    {
                        Console.WriteLine($"Failed to export worksheet index {i}: {exSheet.Message}");
                    }
                }

                Console.WriteLine("All worksheets have been processed.");
            }
            catch (Exception ex)
            {
                // Catch any unexpected errors and report them
                Console.WriteLine($"An error occurred during processing: {ex.Message}");
                Console.WriteLine("Stack Trace:");
                Console.WriteLine(ex.StackTrace);
            }
        }

        private static string GetSafeFileName(string name)
        {
            foreach (char c in Path.GetInvalidFileNameChars())
            {
                name = name.Replace(c, '_');
            }

            // Trim whitespace and limit length to a reasonable size
            name = name.Trim();
            if (name.Length > 100)
            {
                name = name.Substring(0, 100);
            }

            // If the name becomes empty after sanitization, fallback to a GUID
            if (string.IsNullOrEmpty(name))
            {
                name = Guid.NewGuid().ToString();
            }

            return name;
        }
    }
}
