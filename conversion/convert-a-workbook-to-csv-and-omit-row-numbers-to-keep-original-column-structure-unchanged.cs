// Title: Convert an Excel workbook to CSV while preserving column layout and omitting row numbers with Aspose.Cells for .NET
// Common Searches: C# Aspose.Cells export worksheet to CSV without row numbers | How to save an .xlsx file as CSV using TxtSaveOptions in Aspose.Cells | Aspose.Cells CSV conversion keep original column order and no row headers | Convert Excel to comma-separated values in .NET without adding line numbers | Save active sheet as CSV with UTF-8 encoding using Aspose.Cells C#
// Tags: Aspose.Cells TxtSaveOptions CSV configuration | CSV conversion without row numbers Aspose.Cells | preserve column layout CSV Aspose.Cells | UTF-8 CSV output Aspose.Cells | comma separator setting TxtSaveOptions

using System;
using System.IO;
using Aspose.Cells;

namespace WorkbookToCsv
{
    // The example loads an Excel workbook, configures TxtSaveOptions to use a comma separator, UTF‑8 encoding, and disables row‑number export, then saves only the active worksheet as a CSV file that retains the original column structure.
    class Program
    {
        static void Main(string[] args)
        {
            // Determine input and output file paths.
            // If command‑line arguments are supplied, use them; otherwise fall back to defaults.
            string inputPath = args.Length > 0 ? args[0] : "input.xlsx";
            string outputPath = args.Length > 1 ? args[1] : "output.csv";

            try
            {
                // Verify that the input file exists.
                if (!File.Exists(inputPath))
                {
                    Console.Error.WriteLine($"Error: Input file \"{inputPath}\" does not exist.");
                    return;
                }

                // Load the workbook. This will load the first worksheet as the active sheet.
                Workbook workbook = new Workbook(inputPath);

                // Configure CSV (text) save options.
                TxtSaveOptions saveOptions = new TxtSaveOptions
                {
                    // Use comma as the column separator.
                    Separator = ',',
                    // Ensure UTF‑8 encoding so all characters are preserved.
                    Encoding = System.Text.Encoding.UTF8,
                    // Do not export row numbers – Aspose.Cells does not add them by default.
                    // The following options are set only to make the intent explicit.
                    ExportAllSheets = false,          // Export only the active sheet.
                    KeepSeparatorsForBlankRow = false // Do not output extra separators for empty rows.
                };

                // Save the workbook as CSV.
                workbook.Save(outputPath, saveOptions);

                Console.WriteLine($"Workbook \"{Path.GetFileName(inputPath)}\" successfully converted to CSV:");
                Console.WriteLine($"  Output file: {outputPath}");
            }
            catch (Exception ex)
            {
                // Report any unexpected errors.
                Console.Error.WriteLine("An error occurred during conversion:");
                Console.Error.WriteLine(ex.Message);
                Console.Error.WriteLine(ex.StackTrace);
            }
        }
    }
}
