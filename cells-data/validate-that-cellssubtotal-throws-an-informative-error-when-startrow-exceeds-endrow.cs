// Title: How to verify that Cells.Subtotal throws a clear exception when startRow exceeds endRow using Aspose.Cells for .NET
// Common Searches: Aspose.Cells Subtotal method throws exception for startRow greater than endRow in C# | C# unit test for Cells.Subtotal invalid row range error handling | Check exception message contains startRow and endRow when using Cells.Subtotal in Aspose.Cells | Validate error handling of Aspose.Cells Subtotal with reversed row indices | How to catch informative error from Cells.Subtotal with incorrect CellArea in .NET
// Tags: Cells.Subtotal invalid row range handling | Aspose.Cells exception message validation | C# Subtotal method error detection | Excel subtotal row index validation Aspose | Aspose.Cells Subtotal CellArea error

using System;
using Aspose.Cells;

namespace AsposeCellsSubtotalValidation
{
    // The sample creates a workbook, populates a small table, and deliberately defines a CellArea where the zero‑based startRow (5) is greater than endRow (3). It calls cells.Subtotal with this area, catches the resulting exception, and confirms that the exception message references both "startRow" and "endRow" to ensure the error is informative. The workbook is then saved to demonstrate that the rest of the file remains usable.
    class Program
    {
        static void Main(string[] args)
        {
            try
            {
                // Create a new workbook and get the first worksheet
                Workbook workbook = new Workbook();
                Worksheet worksheet = workbook.Worksheets[0];
                Cells cells = worksheet.Cells;

                // Populate a small data range that we will attempt to subtotal
                // A simple table with headers in row 0 and data in rows 1-3
                cells["A1"].PutValue("Item");
                cells["B1"].PutValue("Quantity");
                cells["A2"].PutValue("Apple");
                cells["B2"].PutValue(10);
                cells["A3"].PutValue("Banana");
                cells["B3"].PutValue(20);
                cells["A4"].PutValue("Cherry");
                cells["B4"].PutValue(30);

                // Define parameters for Subtotal
                // Intentionally set startRow greater than endRow to provoke an error
                int startRow = 5;   // zero‑based index (row 6 in Excel)
                int endRow = 3;     // zero‑based index (row 4 in Excel)
                int startColumn = 0; // Column A
                int endColumn = 1;   // Column B
                int groupBy = startColumn; // Group by the first column (A)
                ConsolidationFunction function = ConsolidationFunction.Sum;
                int[] subtotalColumns = new int[] { endColumn }; // Subtotal on column B
                bool replace = true;

                // Build the CellArea with the (invalid) row range
                CellArea area = new CellArea
                {
                    StartRow = startRow,
                    EndRow = endRow,
                    StartColumn = startColumn,
                    EndColumn = endColumn
                };

                Console.WriteLine("Attempting to call Cells.Subtotal with startRow > endRow...");
                try
                {
                    // The Subtotal method requires three additional boolean parameters:
                    // pageBreaks, summaryRows. We pass false for both.
                    cells.Subtotal(area, groupBy, function, subtotalColumns, replace, false, false);
                    // If no exception is thrown, the test has failed
                    Console.WriteLine("ERROR: Cells.Subtotal did NOT throw an exception for invalid row range.");
                }
                catch (Exception ex)
                {
                    // Output the type and message of the caught exception
                    Console.WriteLine($"Caught exception type: {ex.GetType().FullName}");
                    Console.WriteLine($"Exception message: {ex.Message}");

                    // Verify that the message mentions the invalid row range
                    if (ex.Message.IndexOf("startRow", StringComparison.OrdinalIgnoreCase) >= 0 &&
                        ex.Message.IndexOf("endRow", StringComparison.OrdinalIgnoreCase) >= 0)
                    {
                        Console.WriteLine("The exception message is informative about the startRow/endRow issue.");
                    }
                    else
                    {
                        Console.WriteLine("The exception message does NOT clearly reference startRow/endRow.");
                    }
                }

                // Optionally, save the workbook to verify that the rest of the file is still usable
                // (The subtotal operation should not have altered the workbook)
                string outputPath = "SubtotalValidationResult.xlsx";
                workbook.Save(outputPath, SaveFormat.Xlsx);
                Console.WriteLine($"Workbook saved to '{outputPath}'.");
            }
            catch (Exception outerEx)
            {
                // Catch any unexpected exceptions to prevent the program from crashing
                Console.WriteLine($"Unexpected error: {outerEx.GetType().FullName} - {outerEx.Message}");
            }
        }
    }
}
