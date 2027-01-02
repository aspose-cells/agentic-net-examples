using System;
using Aspose.Cells;
using Aspose.Cells.Pivot;

namespace AsposeCellsGetStringValueDemo
{
    class Program
    {
        static void Main(string[] args)
        {
            // Path to the input Excel file. Adjust the path as needed.
            const string inputPath = "input.xlsx";

            // Verify that the file exists.
            if (!System.IO.File.Exists(inputPath))
            {
                Console.WriteLine($"Error: The file \"{inputPath}\" was not found.");
                return;
            }

            try
            {
                // Load the workbook.
                Workbook workbook = new Workbook(inputPath);

                // Access the first worksheet.
                Worksheet worksheet = workbook.Worksheets[0];

                // Ensure that the worksheet contains at least one pivot table.
                if (worksheet.PivotTables.Count == 0)
                {
                    Console.WriteLine("The worksheet does not contain any pivot tables.");
                    return;
                }

                // Get the first pivot table.
                PivotTable pivotTable = worksheet.PivotTables[0];

                // Enable preserving formatting when the pivot table is refreshed.
                // This is the closest concept to “with formatting” for pivot items.
                pivotTable.PreserveFormatting = true;

                // Choose a row field (if any) to obtain its pivot items.
                if (pivotTable.RowFields.Count == 0)
                {
                    Console.WriteLine("The pivot table does not have any row fields.");
                    return;
                }

                // Get the first row field.
                PivotField rowField = pivotTable.RowFields[0];

                // Retrieve the collection of pivot items for that field.
                PivotItemCollection items = rowField.PivotItems;

                // Ensure there is at least one item.
                if (items.Count == 0)
                {
                    Console.WriteLine("The selected pivot field does not contain any items.");
                    return;
                }

                // Demonstrate GetStringValue() on the first pivot item.
                // GetStringValue returns the string representation of the item,
                // taking the pivot's formatting into account when PreserveFormatting is true.
                string itemString = items[0].GetStringValue();

                Console.WriteLine($"Pivot item string value (with formatting): {itemString}");

                // Optionally, save the workbook to verify that no changes were made.
                const string outputPath = "output.xlsx";
                workbook.Save(outputPath);
                Console.WriteLine($"Workbook saved to \"{outputPath}\".");
            }
            catch (Exception ex)
            {
                Console.WriteLine("An exception occurred while processing the workbook:");
                Console.WriteLine(ex.Message);
            }
        }
    }
}