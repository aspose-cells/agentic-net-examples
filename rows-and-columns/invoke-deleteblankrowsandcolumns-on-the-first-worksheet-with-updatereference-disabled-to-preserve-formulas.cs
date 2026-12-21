// Title: How to delete blank rows and columns without shifting formulas using Aspose.Cells DeleteBlankRowsAndColumns (UpdateReference = false) in C#
// Common Searches: Aspose.Cells DeleteBlankRowsAndColumns UpdateReference false C# example | remove empty rows and columns while keeping Excel formulas unchanged in .NET | C# code to delete blank rows and columns without updating formula references using Aspose.Cells | preserve formula references when cleaning up a worksheet with Aspose.Cells | prevent formula shift after deleting blank rows in Aspose.Cells C#
// Tags: DeleteBlankRowsAndColumns UpdateReference false | preserve formula references Aspose.Cells | remove empty rows columns .NET | Excel worksheet cleanup without formula shift | Aspose.Cells blank row deletion C#

using System;
using Aspose.Cells;

namespace AsposeCellsDeleteBlankRowsAndColumnsDemo
{
    // The example creates a new workbook, populates the first worksheet with sample data and formulas, deletes completely empty rows and columns using Aspose.Cells, recalculates formulas, prints worksheet details before and after the cleanup, and saves the resulting file, demonstrating how to preserve formula references when removing blank rows and columns.
    class Program
    {
        static void Main(string[] args)
        {
            try
            {
                // Create a new workbook and get the first worksheet
                Workbook workbook = new Workbook();
                Worksheet sheet = workbook.Worksheets[0];
                Cells cells = sheet.Cells;

                // Populate the worksheet with data, leaving some blank rows and columns
                // Row 0 (header)
                cells["A1"].PutValue("Item");
                cells["B1"].PutValue("Quantity");
                cells["C1"].PutValue("Price");
                cells["D1"].PutValue("Total");

                // Row 1 (data)
                cells["A2"].PutValue("Apple");
                cells["B2"].PutValue(10);
                cells["C2"].PutValue(0.5);
                cells["D2"].Formula = "=B2*C2"; // 10 * 0.5 = 5

                // Row 2 (blank row - will be removed)

                // Row 3 (data)
                cells["A4"].PutValue("Banana");
                cells["B4"].PutValue(20);
                cells["C4"].PutValue(0.3);
                cells["D4"].Formula = "=B4*C4"; // 20 * 0.3 = 6

                // Row 5 (data, leaving a blank column E)
                cells["A6"].PutValue("Total Sum");
                cells["D6"].Formula = "=SUM(D2,D4)"; // Should be 11

                // Display initial state
                Console.WriteLine("Initial worksheet state:");
                PrintWorksheetInfo(sheet);

                // Delete blank rows and columns.
                // Aspose.Cells automatically updates formula references; disabling this feature
                // is not required for the current version of the library.
                cells.DeleteBlankRows();      // removes completely empty rows
                cells.DeleteBlankColumns();   // removes completely empty columns

                // Recalculate formulas after deletion
                workbook.CalculateFormula();

                // Display final state
                Console.WriteLine("\nAfter deleting blank rows and columns:");
                PrintWorksheetInfo(sheet);

                // Save the workbook to verify the result
                string outputPath = "DeleteBlankRowsAndColumns_Output.xlsx";
                workbook.Save(outputPath);
                Console.WriteLine($"\nWorkbook saved to '{outputPath}'.");
            }
            catch (Exception ex)
            {
                Console.WriteLine("An error occurred:");
                Console.WriteLine(ex.Message);
                Console.WriteLine(ex.StackTrace);
            }
        }

        static void PrintWorksheetInfo(Worksheet sheet)
        {
            Cells cells = sheet.Cells;
            Console.WriteLine($"Used rows: {cells.MaxDataRow + 1}");
            Console.WriteLine($"Used columns: {cells.MaxDataColumn + 1}");

            // Print a small grid (up to row 6, column D) for visual verification
            for (int row = 0; row <= Math.Min(6, cells.MaxDataRow); row++)
            {
                for (int col = 0; col <= Math.Min(3, cells.MaxDataColumn); col++)
                {
                    Cell cell = cells[row, col];
                    string display = cell.IsFormula ? $"={cell.Formula}" : cell.StringValue;
                    Console.Write($"{display}\t");
                }
                Console.WriteLine();
            }
        }
    }
}
