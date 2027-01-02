using System;
using System.Globalization;
using Aspose.Cells;
using Aspose.Cells.Pivot;

namespace AsposeCellsGetStringValueDemo
{
    class Program
    {
        static void Main(string[] args)
        {
            // Path to the source Excel file that contains a pivot table.
            // The pivot table should have numeric items displayed in scientific notation (e.g., 1.23E+04).
            const string inputPath = "input.xlsx";
            const string outputPath = "output.xlsx";

            try
            {
                // Load the workbook.
                Workbook workbook = new Workbook(inputPath);

                // Assume the first worksheet contains the pivot table.
                Worksheet worksheet = workbook.Worksheets[0];

                // Verify that at least one pivot table exists.
                if (worksheet.PivotTables.Count == 0)
                {
                    Console.WriteLine("No pivot tables found in the first worksheet.");
                    return;
                }

                // Get the first pivot table.
                PivotTable pivotTable = worksheet.PivotTables[0];

                // Iterate through all row fields of the pivot table.
                foreach (PivotField rowField in pivotTable.RowFields)
                {
                    Console.WriteLine($"Row Field: {rowField.Name}");

                    // Get the collection of pivot items for this field.
                    PivotItemCollection items = rowField.PivotItems;

                    // Iterate through each pivot item.
                    for (int i = 0; i < items.Count; i++)
                    {
                        PivotItem item = items[i];

                        // Get the raw string value without any formatting.
                        // This returns the underlying value as a string (e.g., "1.23E+04").
                        string rawString = item.GetStringValue();

                        Console.WriteLine($"  Item {i}: Raw string = \"{rawString}\"");

                        // Attempt to convert the raw string to a double.
                        // Use InvariantCulture to correctly parse scientific notation.
                        if (double.TryParse(rawString, NumberStyles.Float | NumberStyles.AllowThousands,
                                            CultureInfo.InvariantCulture, out double numericValue))
                        {
                            Console.WriteLine($"    Parsed numeric value = {numericValue}");
                        }
                        else
                        {
                            Console.WriteLine("    Unable to parse the string to a numeric value.");
                        }
                    }
                }

                // Optionally, you can write the parsed numeric values back to the worksheet
                // or perform further calculations. Here we simply save the workbook unchanged.
                workbook.Save(outputPath);
                Console.WriteLine($"Workbook saved to \"{outputPath}\".");
            }
            catch (Exception ex)
            {
                // Report any unexpected errors.
                Console.WriteLine("An error occurred:");
                Console.WriteLine(ex.Message);
                Console.WriteLine(ex.StackTrace);
            }
        }
    }
}