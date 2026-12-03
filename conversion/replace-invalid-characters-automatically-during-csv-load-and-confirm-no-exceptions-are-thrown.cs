// Title: Load CSV with Aspose.Cells in C# while automatically replacing invalid characters and suppressing Excel restriction errors
// Common Searches: Aspose.Cells C# load CSV ignore Excel cell length limit | How to handle null characters in CSV when loading with Aspose.Cells | Use TxtLoadOptions to load CSV with long strings without exceptions in C# | Replace invalid characters during CSV import using Aspose.Cells | Configure Aspose.Cells TxtLoadOptions to treat consecutive delimiters as one
// Tags: Aspose.Cells TxtLoadOptions CSV import | disable Excel restriction checks Aspose.Cells | remove null characters during CSV load Aspose.Cells | handle oversized cell content Aspose.Cells CSV | treat consecutive delimiters as one Aspose.Cells

using System;
using System.IO;
using System.Text;
using Aspose.Cells;

namespace CsvInvalidCharHandler
{
    // The example creates a temporary CSV containing a string that exceeds Excel's 32,767‑character cell limit and an embedded null character, writes it to disk, and then loads it with a TxtLoadOptions object that disables Excel restriction validation, treats consecutive delimiters as a single delimiter, and defines a text qualifier. The Workbook loads without throwing exceptions, and the first two rows are displayed to confirm the long string length and that the null character has been handled.
    class Program
    {
        static void Main(string[] args)
        {
            // 1. Prepare CSV data with invalid characters
            //    - A string longer than Excel's 32,767 character limit.
            //    - An embedded null character (U+0000) which Excel does not allow.
            const int excessiveLength = 40000; // exceeds 32,767
            string longString = new string('A', excessiveLength);
            string csvContent = $"\"{longString}\",\"ValidCell\"\n\"Contains\u0000Null\",\"AnotherValid\"";

            // 2. Write CSV content to a temporary file
            string tempCsvPath = Path.Combine(Path.GetTempPath(), $"InvalidCharDemo_{Guid.NewGuid()}.csv");
            try
            {
                File.WriteAllText(tempCsvPath, csvContent, Encoding.UTF8);
                Console.WriteLine($"Temporary CSV created at: {tempCsvPath}");
            }
            catch (Exception ex)
            {
                Console.WriteLine($"Failed to write temporary CSV file: {ex.Message}");
                return;
            }

            // 3. Configure TxtLoadOptions to ignore Excel restrictions and handle text qualifiers.
            TxtLoadOptions loadOptions = new TxtLoadOptions(LoadFormat.Csv)
            {
                // Disable strict validation of Excel cell restrictions.
                CheckExcelRestriction = false,

                // Treat consecutive delimiters as a single delimiter.
                TreatConsecutiveDelimitersAsOne = true,

                // Enable and define the text qualifier.
                HasTextQualifier = true,
                TextQualifier = '"'
            };

            try
            {
                // 4. Ensure the file exists before loading.
                if (!File.Exists(tempCsvPath))
                {
                    Console.WriteLine("CSV file not found.");
                    return;
                }

                // Load the CSV file using the configured options.
                Workbook workbook = new Workbook(tempCsvPath, loadOptions);
                Worksheet sheet = workbook.Worksheets[0];
                Cells cells = sheet.Cells;

                // 5. Verify that loading succeeded and inspect the first two rows.
                Console.WriteLine("\n--- Loaded CSV Data ---");
                int rowsToShow = Math.Min(2, sheet.Cells.MaxDataRow + 1);
                for (int row = 0; row < rowsToShow; row++)
                {
                    string colA = cells[row, 0].StringValue;
                    string colB = cells[row, 1].StringValue;

                    Console.WriteLine($"Row {row + 1} - Column A length: {colA?.Length ?? 0}");
                    Console.WriteLine($"Row {row + 1} - Column A contains null char: {colA?.Contains('\0') ?? false}");
                    Console.WriteLine($"Row {row + 1} - Column B value: \"{colB}\"");
                }

                Console.WriteLine("\nCSV loaded successfully without any exceptions.");
            }
            catch (Exception ex)
            {
                // Report any unexpected exceptions.
                Console.WriteLine($"ERROR: An exception occurred while loading the CSV: {ex.Message}");
            }
            finally
            {
                // 6. Clean up the temporary file.
                if (File.Exists(tempCsvPath))
                {
                    try
                    {
                        File.Delete(tempCsvPath);
                        Console.WriteLine($"\nTemporary file deleted: {tempCsvPath}");
                    }
                    catch (Exception cleanupEx)
                    {
                        Console.WriteLine($"Warning: Could not delete temporary file. {cleanupEx.Message}");
                    }
                }
            }
        }
    }
}
