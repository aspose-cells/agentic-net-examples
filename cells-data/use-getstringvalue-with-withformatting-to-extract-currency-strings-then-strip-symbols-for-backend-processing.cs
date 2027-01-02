using System;
using System.Globalization;
using System.Text.RegularExpressions;
using Aspose.Cells;
using Aspose.Cells.Pivot;

namespace CurrencyExtractionDemo
{
    class Program
    {
        /// <summary>
        /// Entry point of the demo.
        /// Demonstrates how to retrieve formatted currency strings from a PivotItem using GetStringValue(),
        /// strip the currency symbols, and convert the result to a numeric type for backend processing.
        /// </summary>
        static void Main(string[] args)
        {
            // Path to the source workbook that contains a pivot table with currency values.
            const string inputFile = "input.xlsx";

            // Validate that the file exists.
            if (!System.IO.File.Exists(inputFile))
            {
                Console.WriteLine($"Error: File \"{inputFile}\" not found.");
                return;
            }

            try
            {
                // Load the workbook.
                Workbook workbook = new Workbook(inputFile);

                // Access the first worksheet (index 0).
                Worksheet worksheet = workbook.Worksheets[0];

                // Ensure the worksheet contains at least one pivot table.
                if (worksheet.PivotTables.Count == 0)
                {
                    Console.WriteLine("No pivot tables found in the first worksheet.");
                    return;
                }

                // Get the first pivot table.
                PivotTable pivotTable = worksheet.PivotTables[0];

                // Ensure the pivot table has at least one row field.
                if (pivotTable.RowFields.Count == 0)
                {
                    Console.WriteLine("Pivot table does not contain any row fields.");
                    return;
                }

                // For this demo we will work with the first row field.
                PivotField rowField = pivotTable.RowFields[0];
                PivotItemCollection items = rowField.PivotItems;

                Console.WriteLine($"Processing {items.Count} pivot items from row field \"{rowField.Name}\"...");

                // Regular expression to match any non‑numeric characters except decimal separator and minus sign.
                // This will be used to strip currency symbols, grouping separators, and whitespace.
                // The pattern keeps digits, decimal point, comma (depending on culture), and minus sign.
                string pattern = @"[^\d\.,\-]";

                foreach (PivotItem item in items)
                {
                    // Get the formatted string value of the pivot item.
                    // GetStringValue respects the cell's number format (e.g., "$1,234.56").
                    string formattedValue = item.GetStringValue();

                    // Output the raw formatted string.
                    Console.WriteLine($"Original formatted value: \"{formattedValue}\"");

                    // Remove currency symbols and any other non‑numeric characters.
                    string numericString = Regex.Replace(formattedValue, pattern, string.Empty);

                    // Trim possible leading/trailing whitespace.
                    numericString = numericString.Trim();

                    // Attempt to parse the cleaned string into a decimal.
                    // Use invariant culture to handle both '.' and ',' as decimal separators.
                    if (decimal.TryParse(numericString, NumberStyles.Any, CultureInfo.InvariantCulture, out decimal numericValue))
                    {
                        // Here you would pass numericValue to your backend service / database.
                        Console.WriteLine($"Stripped numeric value: {numericValue}");
                    }
                    else
                    {
                        // If parsing fails, report the issue.
                        Console.WriteLine($"Unable to parse numeric value from \"{numericString}\".");
                    }

                    Console.WriteLine(new string('-', 50));
                }

                // Optionally, you can save the workbook after any modifications.
                // workbook.Save("output.xlsx", SaveFormat.Xlsx);
            }
            catch (Exception ex)
            {
                Console.WriteLine("An exception occurred while processing the workbook:");
                Console.WriteLine(ex.Message);
            }
        }
    }
}