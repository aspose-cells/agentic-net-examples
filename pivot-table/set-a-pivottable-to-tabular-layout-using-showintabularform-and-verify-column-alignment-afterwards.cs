// Title: Apply ShowInTabularForm to an Aspose.Cells PivotTable in C# and programmatically verify non‑merged column headers
// Common Searches: C# Aspose.Cells how to enable tabular layout for a PivotTable | verify that pivot table column headers are not merged after ShowInTabularForm using Aspose.Cells | Aspose.Cells example to check row field repetition in a tabular‑form PivotTable | programmatic validation of PivotTable layout with Aspose.Cells .NET
// Tags: Aspose.Cells ShowInTabularForm pivot layout | C# verify pivot table column header merge Aspose.Cells | tabular form validation for PivotTable Aspose.Cells | Aspose.Cells refresh calculate pivot data | detect merged cells in Aspose.Cells pivot header

using System;
using Aspose.Cells;
using Aspose.Cells.Pivot;

namespace PivotTableTabularFormDemo
{
    // The sample creates a workbook, fills a data sheet, adds a PivotTable, calls ShowInTabularForm to enforce tabular layout, refreshes and calculates the pivot, saves the file, and then runs a verification routine that checks column header cells are not merged, row field cells contain values, and the layout includes the expected number of columns, reporting pass or fail.
    class Program
    {
        static void Main(string[] args)
        {
            try
            {
                // Create a new workbook and set up the data worksheet
                Workbook workbook = new Workbook();
                Worksheet dataSheet = workbook.Worksheets[0];
                dataSheet.Name = "Data";

                // Header row
                dataSheet.Cells["A1"].PutValue("Category");
                dataSheet.Cells["B1"].PutValue("SubCategory");
                dataSheet.Cells["C1"].PutValue("Amount");

                // Sample data
                string[] categories = { "Fruit", "Fruit", "Vegetable", "Vegetable", "Fruit", "Vegetable" };
                string[] subCategories = { "Apple", "Banana", "Carrot", "Broccoli", "Apple", "Carrot" };
                double[] amounts = { 120, 80, 50, 70, 150, 60 };

                for (int i = 0; i < categories.Length; i++)
                {
                    int row = i + 2; // Data starts at row 2
                    dataSheet.Cells[row, 0].PutValue(categories[i]);      // Column A
                    dataSheet.Cells[row, 1].PutValue(subCategories[i]); // Column B
                    dataSheet.Cells[row, 2].PutValue(amounts[i]);       // Column C
                }

                // Add a worksheet for the pivot table
                Worksheet pivotSheet = workbook.Worksheets.Add("Pivot");

                // Create the pivot table
                var options = new PivotTableCreateOptions { IsXlsClassic = true };
                PivotTable pivot = pivotSheet.PivotTables.Add("=Data!A1:C7", 0, 0, options);

                // Configure fields
                pivot.AddFieldToArea(PivotFieldType.Row, "Category");
                pivot.AddFieldToArea(PivotFieldType.Column, "SubCategory");
                pivot.AddFieldToArea(PivotFieldType.Data, "Amount");

                // Set layout to Tabular form
                pivot.ShowInTabularForm();

                // Refresh and calculate the pivot data
                pivot.RefreshData();
                pivot.CalculateData();

                // Save the workbook
                string outputPath = "PivotTableTabularFormDemo.xlsx";
                workbook.Save(outputPath, SaveFormat.Xlsx);
                Console.WriteLine($"Workbook saved to '{outputPath}'.");

                // Verify that the pivot table is in Tabular layout
                bool verificationPassed = VerifyTabularLayout(pivot, pivotSheet);
                Console.WriteLine($"Verification result: {(verificationPassed ? "PASS" : "FAIL")}");

                // Set exit code based on verification
                Environment.ExitCode = verificationPassed ? 0 : 1;
            }
            catch (Exception ex)
            {
                Console.WriteLine($"Error: {ex.Message}");
                Environment.ExitCode = 1;
            }
        }

        private static bool VerifyTabularLayout(PivotTable pivot, Worksheet sheet)
        {
            bool success = true;

            // 1. Ensure column header cells are not merged
            CellArea columnHeaderArea = pivot.ColumnRange;
            for (int row = columnHeaderArea.StartRow; row <= columnHeaderArea.EndRow; row++)
            {
                for (int col = columnHeaderArea.StartColumn; col <= columnHeaderArea.EndColumn; col++)
                {
                    Cell cell = sheet.Cells[row, col];
                    if (cell.IsMerged)
                    {
                        Console.WriteLine($"FAIL: Column header cell {cell.Name} is merged.");
                        success = false;
                    }
                }
            }

            // 2. Ensure row field values are repeated for each column (Tabular form)
            // Row field values reside in the RowRange of the pivot table
            CellArea rowFieldArea = pivot.RowRange;
            for (int row = rowFieldArea.StartRow; row <= rowFieldArea.EndRow; row++)
            {
                Cell rowFieldCell = sheet.Cells[row, rowFieldArea.StartColumn];
                if (rowFieldCell.Type == CellValueType.IsNull ||
                    string.IsNullOrWhiteSpace(rowFieldCell.StringValue))
                {
                    Console.WriteLine($"FAIL: Row field cell {rowFieldCell.Name} is empty (row {row + 1}).");
                    success = false;
                }
            }

            // 3. Basic sanity check: there should be at least one column header and one row field column
            int totalColumns = pivot.ColumnRange.EndColumn - pivot.ColumnRange.StartColumn + 1
                               + pivot.RowRange.EndColumn - pivot.RowRange.StartColumn + 1;
            if (totalColumns < 2)
            {
                Console.WriteLine($"FAIL: Expected at least 2 columns in the pivot layout, but found {totalColumns}.");
                success = false;
            }

            return success;
        }
    }
}
