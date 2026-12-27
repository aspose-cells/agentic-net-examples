using System;
using System.Globalization;
using System.IO;
using Aspose.Cells;
using Aspose.Cells.Pivot;

namespace AsposeCellsScientificNotationDemo
{
    class Program
    {
        static void Main(string[] args)
        {
            // Path to the source Excel file that contains a pivot table.
            // The file must exist in the same folder as the executable or provide a full path.
            const string inputFile = "input.xlsx";

            if (!File.Exists(inputFile))
            {
                Console.Error.WriteLine($"Error: The file \"{inputFile}\" was not found.");
                return;
            }

            try
            {
                // Load the workbook.
                Workbook workbook = new Workbook(inputFile);

                // Assume the first worksheet contains the pivot table we are interested in.
                Worksheet worksheet = workbook.Worksheets[0];

                if (worksheet.PivotTables.Count == 0)
                {
                    Console.Error.WriteLine("Error: No pivot tables found in the first worksheet.");
                    return;
                }

                // Get the first pivot table.
                PivotTable pivotTable = worksheet.PivotTables[0];

                // Iterate through all row fields and their items.
                Console.WriteLine("Extracting raw string values from pivot items (unformatted):");
                foreach (PivotField rowField in pivotTable.RowFields)
                {
                    Console.WriteLine($"Row Field: {rowField.Name}");
                    PivotItemCollection items = rowField.PivotItems;

                    for (int i = 0; i < items.Count; i++)
                    {
                        PivotItem item = items[i];

                        // GetStringValue returns the raw string without any formatting.
                        string rawValue = item.GetStringValue();

                        // Display the raw string.
                        Console.Write($"  Item {i}: Raw string = \"{rawValue}\"");

                        // Attempt to convert the raw string to a double.
                        // Scientific notation such as "1.23E+04" is handled by Double.TryParse with Float style.
                        if (double.TryParse(rawValue, NumberStyles.Float, CultureInfo.InvariantCulture, out double numericValue))
                        {
                            Console.WriteLine($", Parsed numeric = {numericValue}");
                        }
                        else
                        {
                            Console.WriteLine(", Unable to parse as numeric.");
                        }
                    }
                }

                // Optionally, demonstrate the same extraction from data cells (non‑pivot) using Cells.
                // This shows how to get the unformatted string from a regular cell.
                Console.WriteLine("\nExtracting raw string values from regular cells:");
                Cells cells = worksheet.Cells;
                // Example: read cells A1 through A5 (adjust as needed).
                for (int row = 0; row < 5; row++)
                {
                    Cell cell = cells[row, 0]; // Column A
                    string cellRaw = cell.StringValue; // This returns the displayed string, which may be formatted.
                    // To get the underlying value without formatting, use the Value property and convert.
                    object rawObj = cell.Value;
                    string rawFromValue = rawObj?.ToString() ?? string.Empty;

                    Console.Write($"  Cell {cell.Name}: Displayed = \"{cellRaw}\", Underlying = \"{rawFromValue}\"");

                    if (double.TryParse(rawFromValue, NumberStyles.Float, CultureInfo.InvariantCulture, out double cellNumber))
                    {
                        Console.WriteLine($", Parsed numeric = {cellNumber}");
                    }
                    else
                    {
                        Console.WriteLine(", Unable to parse as numeric.");
                    }
                }

                // Save a copy of the workbook to demonstrate that no changes were made.
                string outputFile = "output_copy.xlsx";
                workbook.Save(outputFile);
                Console.WriteLine($"\nWorkbook saved as \"{outputFile}\".");
            }
            catch (Exception ex)
            {
                Console.Error.WriteLine($"Exception occurred: {ex.Message}");
                Console.Error.WriteLine(ex.StackTrace);
            }
        }
    }
}