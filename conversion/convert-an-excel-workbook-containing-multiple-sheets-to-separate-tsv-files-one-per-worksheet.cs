// Title: Export each worksheet of an Excel workbook to separate TSV files with Aspose.Cells for .NET
// Common Searches: C# Aspose.Cells save each worksheet as individual TSV file | How to generate tab-separated files from multiple sheets using Aspose.Cells | Export Excel workbook sheets to separate .tsv files in .NET | Aspose.Cells TxtSaveOptions Tsv per-sheet conversion example | Create safe file names for worksheet tabs when saving as TSV in C#
// Tags: Aspose.Cells per-sheet TSV export | TxtSaveOptions SaveFormat.Tsv configuration | worksheet name sanitization for file system | export active sheet only Aspose.Cells | batch convert Excel sheets to TSV .NET

using System;
using System.IO;
using System.Text;
using Aspose.Cells;

namespace ExcelToTsvConverter
{
    // The C# program loads an Excel workbook with Aspose.Cells, iterates through all worksheets, sanitizes each sheet name for a safe file name, and saves each sheet as an individual UTF‑8 encoded TSV file using TxtSaveOptions configured for TSV output. Files are written to a specified output directory.
    class Program
    {
        static void Main(string[] args)
        {
            try
            {
                // Resolve input workbook path
                string inputPath = args.Length > 0 ? args[0] : "input.xlsx";
                if (!File.Exists(inputPath))
                {
                    Console.Error.WriteLine($"Error: Input file \"{inputPath}\" does not exist.");
                    return;
                }

                // Resolve output directory
                string outputDir = args.Length > 1 ? args[1] : Path.Combine(Path.GetDirectoryName(inputPath) ?? Environment.CurrentDirectory, "output");
                if (!Directory.Exists(outputDir))
                {
                    Directory.CreateDirectory(outputDir);
                }

                // Load the workbook
                Workbook workbook = new Workbook(inputPath);
                int sheetCount = workbook.Worksheets.Count;

                Console.WriteLine($"Loaded workbook \"{inputPath}\" with {sheetCount} worksheet(s).");
                Console.WriteLine($"TSV files will be saved to \"{outputDir}\".");

                // Iterate over each worksheet and save as separate TSV
                for (int i = 0; i < sheetCount; i++)
                {
                    Worksheet sheet = workbook.Worksheets[i];
                    // Set the current sheet as active for saving
                    workbook.Worksheets.ActiveSheetIndex = i;

                    // Build a safe file name from the worksheet name
                    string safeSheetName = GetSafeFileName(sheet.Name);
                    string outputPath = Path.Combine(outputDir, $"{safeSheetName}.tsv");

                    // Configure TxtSaveOptions for TSV output
                    TxtSaveOptions saveOptions = new TxtSaveOptions(SaveFormat.Tsv);
                    saveOptions.Separator = '\t';               // Tab character as delimiter
                    saveOptions.ExportAllSheets = false;        // Export only the active sheet
                    saveOptions.Encoding = Encoding.UTF8;       // UTF-8 encoding
                    saveOptions.KeepSeparatorsForBlankRow = false;
                    saveOptions.TrimLeadingBlankRowAndColumn = true;

                    // Save the active sheet as TSV
                    workbook.Save(outputPath, saveOptions);
                    Console.WriteLine($"Worksheet \"{sheet.Name}\" saved as \"{outputPath}\".");
                }

                Console.WriteLine("All worksheets have been successfully converted to TSV files.");
            }
            catch (Exception ex)
            {
                Console.Error.WriteLine($"An unexpected error occurred: {ex.Message}");
                Console.Error.WriteLine(ex.StackTrace);
            }
        }

        /// <summary>
        /// Replaces characters that are invalid in file names with an underscore.
        /// </summary>
        private static string GetSafeFileName(string name)
        {
            if (string.IsNullOrEmpty(name))
                return "Sheet";

            char[] invalidChars = Path.GetInvalidFileNameChars();
            StringBuilder sb = new StringBuilder(name.Length);
            foreach (char c in name)
            {
                sb.Append(Array.IndexOf(invalidChars, c) >= 0 ? '_' : c);
            }
            return sb.ToString();
        }
    }
}
