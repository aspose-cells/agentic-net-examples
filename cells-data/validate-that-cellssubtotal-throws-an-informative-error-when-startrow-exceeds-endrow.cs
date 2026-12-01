// Title: How to verify that Cells.Subtotal throws a clear exception when startRow is greater than endRow in Aspose.Cells for .NET
// Common Searches: Aspose.Cells Subtotal throws exception when startRow > endRow C# example | validate range parameters for Cells.Subtotal in .NET | catch informative error from Cells.Subtotal with reversed row indices | unit test for Cells.Subtotal invalid row range Aspose.Cells | error message content for Aspose.Cells Subtotal invalid range
// Tags: Aspose.Cells Subtotal invalid range | Cells.Subtotal exception handling C# | validate startRow endRow order Aspose.Cells | Aspose.Cells error message verification | subtotal range parameter validation .NET

using System;
using Aspose.Cells;

namespace AsposeCellsSubtotalValidation
{
    // The example creates a workbook, fills sample data, defines a CellArea where startRow (5) exceeds endRow (3), calls Cells.Subtotal with this invalid range, catches the Aspose.Cells.Exception, and checks that the exception message includes keywords like "start row", "end row" or "range" to confirm the error is informative.
    class Program
    {
        static void Main(string[] args)
        {
            try
            {
                // Create a new workbook and get the first worksheet
                using (Workbook workbook = new Workbook())
                {
                    Worksheet sheet = workbook.Worksheets[0];
                    Cells cells = sheet.Cells;

                    // Populate sample data required for the subtotal operation
                    cells["A1"].PutValue("Item");
                    cells["B1"].PutValue("Quantity");
                    cells["A2"].PutValue("Apple");
                    cells["B2"].PutValue(10);
                    cells["A3"].PutValue("Banana");
                    cells["B3"].PutValue(20);
                    cells["A4"].PutValue("Cherry");
                    cells["B4"].PutValue(30);

                    // Define an invalid range where startRow > endRow (zero‑based indices)
                    int startRow = 5;      // row 6 in Excel
                    int endRow = 3;        // row 4 in Excel
                    int startColumn = 0;   // column A
                    int endColumn = 1;     // column B

                    Console.WriteLine("Attempting to apply Subtotal with startRow > endRow...");

                    try
                    {
                        // Build the cell area with the invalid row order
                        CellArea area = CellArea.CreateCellArea(startRow, startColumn, endRow, endColumn);

                        // Apply subtotal using the overload that requires all parameters.
                        // groupBy = 0 (first column), subtotal on column 1, no replace, no page breaks, no summary rows.
                        cells.Subtotal(area, 0, ConsolidationFunction.Sum, new int[] { 1 }, false, false, false);

                        // If no exception is thrown, the test has failed
                        Console.WriteLine("ERROR: No exception was thrown. The method did not validate the range.");
                    }
                    catch (Exception ex)
                    {
                        // Aspose.Cells throws Aspose.Cells.Exception (derived from System.Exception)
                        Console.WriteLine("Caught expected exception:");
                        Console.WriteLine($"Type: {ex.GetType().FullName}");
                        Console.WriteLine($"Message: {ex.Message}");

                        // Simple validation that the message is informative
                        if (ex.Message.IndexOf("start row", StringComparison.OrdinalIgnoreCase) >= 0 ||
                            ex.Message.IndexOf("end row", StringComparison.OrdinalIgnoreCase) >= 0 ||
                            ex.Message.IndexOf("range", StringComparison.OrdinalIgnoreCase) >= 0)
                        {
                            Console.WriteLine("The exception message appears to be informative.");
                        }
                        else
                        {
                            Console.WriteLine("The exception message may not be sufficiently informative.");
                        }
                    }
                }
            }
            catch (Exception unexpectedEx)
            {
                // Catch any unexpected errors to prevent the program from crashing
                Console.WriteLine("An unexpected error occurred:");
                Console.WriteLine(unexpectedEx);
            }
        }
    }
}
