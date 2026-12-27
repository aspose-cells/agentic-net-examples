using System;
using Aspose.Cells;
using Aspose.Cells.Tables;

namespace AsposeCellsTableToRangeFilterDemo
{
    class Program
    {
        static void Main(string[] args)
        {
            // Create a new workbook and get the first worksheet
            Workbook workbook = new Workbook();
            Worksheet worksheet = workbook.Worksheets[0];
            Cells cells = worksheet.Cells;

            // Populate the worksheet with sample data (5 columns, 10 rows)
            for (int col = 0; col < 5; col++)
            {
                // Header row
                cells[0, col].PutValue($"Header{col + 1}");
            }

            for (int row = 1; row <= 9; row++)
            {
                for (int col = 0; col < 5; col++)
                {
                    cells[row, col].PutValue($"R{row}C{col + 1}");
                }
            }

            // Add a ListObject (table) that covers the data range A1:E10
            int tableIndex = worksheet.ListObjects.Add(0, 0, 9, 4, true);
            ListObject table = worksheet.ListObjects[tableIndex];
            table.TableStyleType = TableStyleType.TableStyleMedium2;

            // OPTIONAL: Apply a simple filter while the object is still a table (just to show normal usage)
            // table.AutoFilter.Filter(0, "R5C1"); // Uncomment if you want to test normal filter before conversion

            // Convert the table back to a normal range
            TableToRangeOptions options = new TableToRangeOptions(); // default options
            table.ConvertToRange(options);

            // At this point the ListObject has been removed from the worksheet.
            // Attempt to apply a filter using the former ListObject reference.
            // This should raise an exception because the underlying table no longer exists.
            try
            {
                // The AutoFilter property is still accessible on the stale ListObject instance,
                // but invoking any method on it will throw an InvalidOperationException.
                table.AutoFilter.Filter(0, "Header1");
                Console.WriteLine("Filter applied successfully (unexpected).");
            }
            catch (Exception ex)
            {
                // Capture and display the expected exception details
                Console.WriteLine("Expected exception caught while applying filter to a converted range:");
                Console.WriteLine($"Exception Type: {ex.GetType().FullName}");
                Console.WriteLine($"Message: {ex.Message}");
            }

            // Save the workbook to verify the conversion succeeded
            string outputPath = "TableConvertedToRange.xlsx";
            workbook.Save(outputPath, SaveFormat.Xlsx);
            Console.WriteLine($"Workbook saved to '{outputPath}'.");
        }
    }
}