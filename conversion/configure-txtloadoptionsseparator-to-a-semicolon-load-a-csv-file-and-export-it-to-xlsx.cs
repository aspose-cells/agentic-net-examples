// Title: C# example: Set TxtLoadOptions.Separator to ';' for semicolon‑delimited CSV and convert it to XLSX using Aspose.Cells
// Common Searches: how to load a semicolon delimited CSV file with Aspose.Cells in C# | Aspose.Cells TxtLoadOptions separator property example for CSV to Excel conversion | convert CSV with custom delimiter to XLSX using .NET Aspose.Cells | C# code to read CSV using semicolon as delimiter and save as .xlsx | Aspose.Cells load options for non‑comma CSV files in C#
// Tags: TxtLoadOptions separator property | semicolon delimited CSV import | CSV to XLSX conversion C# | custom CSV delimiter Aspose.Cells | save workbook as Xlsx format

using System;
using System.IO;
using Aspose.Cells;

namespace CsvToXlsxConverter
{
    // The sample program creates a semicolon‑delimited CSV if missing, configures TxtLoadOptions.Separator to ';', loads the CSV into an Aspose.Cells Workbook, and saves the workbook as an XLSX file, demonstrating custom delimiter handling and CSV‑to‑Excel conversion in C#.
    class Program
    {
        static void Main(string[] args)
        {
            // Define file names (can be overridden by command‑line arguments)
            string csvPath = args.Length > 0 ? args[0] : "input_semicolon.csv";
            string xlsxPath = args.Length > 1 ? args[1] : "output.xlsx";

            try
            {
                // Ensure a CSV file exists. If not, create a simple one using ';' as separator.
                if (!File.Exists(csvPath))
                {
                    Console.WriteLine($"CSV file \"{csvPath}\" not found. Creating a sample file.");
                    string[] sampleLines =
                    {
                        "Name;Age;City",
                        "John Doe;30;New York",
                        "Alice Smith;25;London",
                        "Bob Johnson;40;Sydney"
                    };
                    File.WriteAllLines(csvPath, sampleLines);
                    Console.WriteLine($"Sample CSV file created at \"{Path.GetFullPath(csvPath)}\".");
                }

                // Configure load options to use semicolon as the column separator.
                TxtLoadOptions loadOptions = new TxtLoadOptions
                {
                    Separator = ';'               // Set the separator character to semicolon.
                };

                // Load the CSV file into a Workbook using the configured options.
                Console.WriteLine($"Loading CSV file \"{csvPath}\" with semicolon separator...");
                Workbook workbook = new Workbook(csvPath, loadOptions);
                Console.WriteLine("CSV file loaded successfully.");

                // Save the workbook as an XLSX file.
                Console.WriteLine($"Saving workbook as XLSX to \"{xlsxPath}\"...");
                workbook.Save(xlsxPath, SaveFormat.Xlsx);
                Console.WriteLine("Workbook saved successfully.");

                // Optional: display a few cell values to confirm correct loading.
                Worksheet sheet = workbook.Worksheets[0];
                Console.WriteLine("First few rows from the loaded data:");
                for (int row = 0; row < Math.Min(5, sheet.Cells.MaxDataRow + 1); row++)
                {
                    string rowValues = "";
                    for (int col = 0; col <= sheet.Cells.MaxDataColumn; col++)
                    {
                        rowValues += sheet.Cells[row, col].StringValue;
                        if (col < sheet.Cells.MaxDataColumn) rowValues += " | ";
                    }
                    Console.WriteLine(rowValues);
                }
            }
            catch (Exception ex)
            {
                Console.Error.WriteLine("An error occurred during conversion:");
                Console.Error.WriteLine(ex.Message);
                Console.Error.WriteLine(ex.StackTrace);
                Environment.Exit(1);
            }
        }
    }
}
