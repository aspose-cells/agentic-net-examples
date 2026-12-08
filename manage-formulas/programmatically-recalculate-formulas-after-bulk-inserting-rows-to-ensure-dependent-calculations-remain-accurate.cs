// Title: How to recalculate formulas after bulk inserting rows with Aspose.Cells for .NET (C#)
// Common Searches: Aspose.Cells C# recalculate workbook formulas after inserting multiple rows | bulk insert rows and update dependent SUM formula using Aspose.Cells .NET | C# example for InsertRows method and automatic formula refresh in Excel file | recalculate all formulas in Aspose.Cells after row insertion programmatically | using Workbook.CalculateFormula after adding rows with Aspose.Cells in C#
// Tags: InsertRows API Aspose.Cells | Workbook.CalculateFormula method | dynamic range SUM formula Aspose.Cells | bulk row insertion Excel C# | formula refresh after row insert Aspose.Cells

using System;
using System.IO;
using Aspose.Cells;

namespace BulkInsertRecalculateDemo
{
    // Demonstrates creating a workbook, adding a header and data rows, defining a SUM formula, inserting multiple rows with InsertRows, populating the new rows, invoking Workbook.CalculateFormula to refresh all dependent formulas, and saving the updated Excel file.
    class Program
    {
        static void Main(string[] args)
        {
            // Path to output workbook
            string outputPath = Path.Combine(Directory.GetCurrentDirectory(), "BulkInsertRecalcDemo.xlsx");

            try
            {
                // 1. Create a new workbook and get the first worksheet
                Workbook workbook = new Workbook();
                Worksheet sheet = workbook.Worksheets[0];
                Cells cells = sheet.Cells;

                // 2. Populate initial data (header + 4 data rows)
                cells["A1"].PutValue("Item");
                cells["B1"].PutValue("Quantity");
                cells["A2"].PutValue("Apple");
                cells["B2"].PutValue(10);
                cells["A3"].PutValue("Banana");
                cells["B3"].PutValue(20);
                cells["A4"].PutValue("Cherry");
                cells["B4"].PutValue(30);
                cells["A5"].PutValue("Date");
                cells["B5"].PutValue(40);

                // 3. Add a formula that sums the Quantity column
                // The range will automatically adjust when rows are inserted if we use whole column reference.
                // Here we use a dynamic range that starts at B2 and goes down to the last used row.
                cells["B6"].Formula = "=SUM(B2:B5)";
                cells["A6"].PutValue("Total");

                // 4. Save the workbook before insertion (optional, just for inspection)
                workbook.Save("BeforeInsertion.xlsx", SaveFormat.Xlsx);

                // 5. Bulk insert 3 rows after the header (i.e., before the original data rows)
                // InsertRows(startRow, totalRows) where startRow is zero‑based.
                // We want to insert at row index 1 (Excel row 2) to push existing data down.
                sheet.Cells.InsertRows(1, 3);

                // 6. Populate the newly inserted rows with additional data
                // Note: After insertion, original data has moved down. New rows are at Excel rows 2‑4 (indices 1‑3).
                cells["A2"].PutValue("Elderberry");
                cells["B2"].PutValue(15);
                cells["A3"].PutValue("Fig");
                cells["B3"].PutValue(25);
                cells["A4"].PutValue("Grape");
                cells["B4"].PutValue(35);

                // 7. Recalculate all formulas in the workbook.
                // Using default calculation options (recursive = true) ensures formulas that depend on other sheets are also updated.
                workbook.CalculateFormula();

                // 8. Alternatively, you can recalculate a specific worksheet with custom options:
                // CalculationOptions opts = new CalculationOptions { Recursive = true };
                // sheet.CalculateFormula(opts, true);

                // 9. Verify the result by reading the calculated total
                Console.WriteLine("Calculated Total (cell B6): " + cells["B6"].StringValue);

                // 10. Save the final workbook
                workbook.Save(outputPath, SaveFormat.Xlsx);
                Console.WriteLine($"Workbook saved successfully to: {outputPath}");
            }
            catch (Exception ex)
            {
                Console.WriteLine("An error occurred during processing:");
                Console.WriteLine(ex.Message);
                Console.WriteLine(ex.StackTrace);
            }
        }
    }
}
