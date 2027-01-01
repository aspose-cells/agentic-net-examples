// Title: Load a CSV file into an Aspose.Cells Workbook with a custom delimiter and header row handling in C#
// Common Searches: Aspose.Cells C# load CSV with semicolon delimiter and header row | How to import a CSV file as Excel using TxtLoadOptions in .NET | Set custom separator for CSV import in Aspose.Cells workbook | Treat first row as column headers when loading CSV with Aspose.Cells | Convert CSV to XLSX in C# using Aspose.Cells TxtLoadOptions | Load CSV file into workbook specifying delimiter character in C#
// Tags: Csv import with custom delimiter Aspose.Cells | HeaderRowsCount TxtLoadOptions usage | LoadFormat.Csv workbook loading C# | Convert CSV to XLSX Aspose.Cells | TxtLoadOptions separator configuration

using System;
using System.IO;
using Aspose.Cells;

namespace CsvLoadExample
{
    // Demonstrates loading a CSV file into an Aspose.Cells Workbook in C# by configuring TxtLoadOptions with a custom separator and HeaderRowsCount=1, displays the header and sample data rows, and saves the result as an XLSX file; includes fallback creation of a sample CSV when no path is supplied.
    class Program
    {
        /// <param name="args">
        /// args[0] - path to the CSV file (required)
        /// args[1] - delimiter character (optional, default is comma)
        /// </param>
        static void Main(string[] args)
        {
            try
            {
                // -----------------------------------------------------------------
                // Resolve input parameters
                // -----------------------------------------------------------------
                string csvPath;
                char delimiter = ',';

                if (args.Length == 0)
                {
                    // No arguments supplied – create a temporary CSV file for demo purposes
                    csvPath = CreateSampleCsv(out delimiter);
                    Console.WriteLine($"No CSV path supplied. Created sample file at: {csvPath}");
                }
                else
                {
                    csvPath = args[0];
                    if (!File.Exists(csvPath))
                    {
                        Console.Error.WriteLine($"Error: The file \"{csvPath}\" does not exist.");
                        return;
                    }

                    if (args.Length > 1 && !string.IsNullOrEmpty(args[1]))
                    {
                        if (args[1].Length != 1)
                        {
                            Console.Error.WriteLine("Error: Delimiter must be a single character.");
                            return;
                        }
                        delimiter = args[1][0];
                    }
                }

                // -----------------------------------------------------------------
                // Configure TxtLoadOptions
                // -----------------------------------------------------------------
                TxtLoadOptions loadOptions = new TxtLoadOptions(LoadFormat.Csv)
                {
                    // Set the delimiter character
                    Separator = delimiter,

                    // Treat the first row as header rows
                    HeaderRowsCount = 1,

                    // Optional: treat consecutive delimiters as one (depends on CSV format)
                    TreatConsecutiveDelimitersAsOne = false,

                    // Optional: do not interpret leading single quote as formatting
                    TreatQuotePrefixAsValue = true
                };

                // -----------------------------------------------------------------
                // Load the CSV into a Workbook
                // -----------------------------------------------------------------
                Workbook workbook = new Workbook(csvPath, loadOptions);
                Worksheet sheet = workbook.Worksheets[0];
                Cells cells = sheet.Cells;

                // -----------------------------------------------------------------
                // Demonstrate that the first row is treated as header
                // -----------------------------------------------------------------
                Console.WriteLine("=== Header Row (Row 0) ===");
                for (int col = 0; col <= cells.MaxDataColumn; col++)
                {
                    Console.Write($"{cells[0, col].StringValue}\t");
                }
                Console.WriteLine();

                // Print a few data rows (skip the header)
                Console.WriteLine("\n=== Data Rows ===");
                int rowsToShow = Math.Min(5, cells.MaxDataRow); // show up to 5 data rows
                for (int row = 1; row <= rowsToShow; row++)
                {
                    for (int col = 0; col <= cells.MaxDataColumn; col++)
                    {
                        Console.Write($"{cells[row, col].StringValue}\t");
                    }
                    Console.WriteLine();
                }

                // -----------------------------------------------------------------
                // Optionally, save the workbook to an Excel file to verify the load
                // -----------------------------------------------------------------
                string outputXlsx = Path.ChangeExtension(csvPath, ".xlsx");
                workbook.Save(outputXlsx, SaveFormat.Xlsx);
                Console.WriteLine($"\nWorkbook saved as Excel file: {outputXlsx}");
            }
            catch (Exception ex)
            {
                Console.Error.WriteLine($"An exception occurred: {ex.Message}");
                Console.Error.WriteLine(ex.StackTrace);
            }
        }

        /// <summary>
        /// Creates a temporary CSV file with sample data and returns its path.
        /// Also outputs the delimiter used (comma).
        /// </summary>
        private static string CreateSampleCsv(out char delimiter)
        {
            delimiter = ',';
            string[] lines =
            {
                "Name,Age,Country",
                "Alice,30,USA",
                "Bob,25,Canada",
                "Charlie,28,UK",
                "Diana,22,Australia"
            };

            string tempFile = Path.Combine(Path.GetTempPath(), $"Sample_{Guid.NewGuid():N}.csv");
            File.WriteAllLines(tempFile, lines);
            return tempFile;
        }
    }
}
