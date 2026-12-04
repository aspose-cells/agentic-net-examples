// Title: Convert an Excel workbook to CSV while redacting emails, phone numbers, and SSNs using regex with Aspose.Cells for .NET
// Common Searches: how to export an .xlsx to .csv and mask personal data with Aspose.Cells in C# | C# regex to redact email addresses and phone numbers in Excel before CSV conversion using Aspose.Cells | Aspose.Cells TxtSaveOptions CSV export with privacy masking of worksheet cells | mask sensitive information in Excel workbook cells using compiled regular expressions in .NET
// Tags: Aspose.Cells CSV export with regex masking | regex privacy redaction of Excel cells C# | TxtSaveOptions configuration for CSV in Aspose.Cells | mask personal identifiers in workbook using Aspose.Cells | iterate worksheet cells for data sanitization C#

using System;
using System.IO;
using System.Text;
using System.Text.RegularExpressions;
using Aspose.Cells;

namespace WorkbookToCsvMasking
{
    // The example loads an .xlsx file with Aspose.Cells, scans every string cell across all worksheets, and applies compiled regular‑expression patterns to replace email addresses, US phone numbers, and US Social Security Numbers. After masking, the active sheet is saved as a UTF‑8, comma‑delimited CSV using TxtSaveOptions configured for CSV output.
    class Program
    {
        static void Main(string[] args)
        {
            // Paths – adjust as needed. The input file must exist.
            string inputPath = "input.xlsx";
            string outputPath = "output.csv";

            if (!File.Exists(inputPath))
            {
                Console.Error.WriteLine($"Error: Input file \"{inputPath}\" does not exist.");
                return;
            }

            try
            {
                // Load the workbook.
                Workbook workbook = new Workbook(inputPath);

                // Mask sensitive data in all worksheets.
                MaskWorkbookSensitiveData(workbook);

                // Configure CSV (text) save options.
                TxtSaveOptions saveOptions = new TxtSaveOptions(SaveFormat.Csv)
                {
                    Separator = ',',                     // Use comma as delimiter.
                    Encoding = Encoding.UTF8,            // UTF‑8 encoding.
                    ExportAllSheets = false,             // Export only the active sheet (default behavior).
                    ExportQuotePrefix = false,
                    KeepSeparatorsForBlankRow = false,
                    TrimLeadingBlankRowAndColumn = true
                };

                // Save as CSV.
                workbook.Save(outputPath, saveOptions);
                Console.WriteLine($"Workbook successfully converted and saved to \"{outputPath}\".");
            }
            catch (Exception ex)
            {
                Console.Error.WriteLine($"An error occurred: {ex.Message}");
                Console.Error.WriteLine(ex.StackTrace);
            }
        }

        /// <summary>
        /// Iterates through all cells of the workbook and masks data that matches
        /// predefined regular‑expression patterns (e.g., email, phone, SSN).
        /// </summary>
        /// <param name="workbook">The workbook to process.</param>
        private static void MaskWorkbookSensitiveData(Workbook workbook)
        {
            // Define regex patterns and their replacement text.
            var patterns = new (Regex regex, string replacement)[]
            {
                // Email addresses.
                (new Regex(@"[a-zA-Z0-9._%+-]+@[a-zA-Z0-9.-]+\.[a-zA-Z]{2,}", RegexOptions.Compiled), "[EMAIL REDACTED]"),
                // US phone numbers (e.g., 123-456-7890, 123 456 7890, 1234567890).
                (new Regex(@"\b\d{3}[-.\s]?\d{3}[-.\s]?\d{4}\b", RegexOptions.Compiled), "[PHONE REDACTED]"),
                // US Social Security Numbers (e.g., 123-45-6789).
                (new Regex(@"\b\d{3}-\d{2}-\d{4}\b", RegexOptions.Compiled), "[SSN REDACTED]")
            };

            foreach (Worksheet sheet in workbook.Worksheets)
            {
                Cells cells = sheet.Cells;
                // Iterate over all used cells to avoid scanning the entire 1M+ rows.
                foreach (Cell cell in cells)
                {
                    if (cell.Type == CellValueType.IsString)
                    {
                        string original = cell.StringValue;
                        string masked = ApplyMasking(original, patterns);
                        if (!masked.Equals(original, StringComparison.Ordinal))
                        {
                            cell.PutValue(masked);
                        }
                    }
                }
            }
        }

        /// <summary>
        /// Applies all regex replacements to the input text.
        /// </summary>
        /// <param name="input">Original cell text.</param>
        /// <param name="patterns">Array of regex/replacement tuples.</param>
        /// <returns>Masked text.</returns>
        private static string ApplyMasking(string input, (Regex regex, string replacement)[] patterns)
        {
            string result = input;
            foreach (var (regex, replacement) in patterns)
            {
                result = regex.Replace(result, replacement);
            }
            return result;
        }
    }
}
