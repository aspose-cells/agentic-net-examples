// Title: How to apply an IF formula to a ListObject column and automatically expand the table with new rows using Aspose.Cells for .NET (C#)
// Common Searches: Aspose.Cells C# set IF formula on table column using structured references | programmatically add rows to a ListObject and update its range in Aspose.Cells | recalculate formulas after resizing an Aspose.Cells table in C# | example of using Aspose.Cells to create a table, assign IF formula, and expand it | C# Aspose.Cells table resize and formula refresh after inserting data
// Tags: assign IF structured reference formula to ListObject column | dynamically extend ListObject range in Aspose.Cells | force workbook formula calculation after table modification | structured reference usage in Aspose.Cells formulas | programmatic population of Aspose.Cells table rows C#

using System;
using Aspose.Cells;
using Aspose.Cells.Tables;

namespace AsposeCellsTableFormulaIfDemo
{
    // The example creates a workbook, defines a ListObject covering A1:B5, sets an IF formula on the 'Result' column using structured references, adds three new rows with values, resizes the table to include them, recalculates all formulas, and saves the file as TableFormulaIfDemo.xlsx.
    class Program
    {
        static void Main(string[] args)
        {
            try
            {
                // 1. Create a new workbook and get the first worksheet
                Workbook workbook = new Workbook();
                Worksheet sheet = workbook.Worksheets[0];

                // 2. Populate initial data
                // Header row
                sheet.Cells["A1"].PutValue("Value");
                sheet.Cells["B1"].PutValue("Result");

                // Sample numeric values
                sheet.Cells["A2"].PutValue(5);
                sheet.Cells["A3"].PutValue(12);
                sheet.Cells["A4"].PutValue(8);
                sheet.Cells["A5"].PutValue(20);

                // 3. Create a table (ListObject) that covers the data range A1:B5
                // The last parameter 'true' indicates that the range includes a header row
                int tableIndex = sheet.ListObjects.Add(0, 0, 4, 1, true);
                ListObject table = sheet.ListObjects[tableIndex];
                table.DisplayName = "ValuesTable";
                table.ShowTotals = false;

                // 4. Set an IF formula for the "Result" column (second column of the table)
                // Using structured references: [@Value] refers to the current row's "Value" column
                ListColumn resultColumn = table.ListColumns[1]; // zero‑based index
                resultColumn.Name = "Result";
                resultColumn.Formula = "=IF([@Value]>10,\"High\",\"Low\")";

                // 5. Recalculate formulas so that the initial rows have their Result values filled
                workbook.CalculateFormula();

                Console.WriteLine("Initial table data:");
                PrintTableResults(sheet, table);

                // 6. Add new rows of data below the existing table
                // We'll add three new rows with values 3, 15, and 30
                int rowsToAdd = 3;
                int startRowForNewData = table.EndRow + 1; // first empty row after the table

                // Populate the new values in column A
                sheet.Cells[startRowForNewData, 0].PutValue(3);
                sheet.Cells[startRowForNewData + 1, 0].PutValue(15);
                sheet.Cells[startRowForNewData + 2, 0].PutValue(30);

                // 7. Resize the table to include the newly added rows
                int originalRowCount = table.EndRow - table.StartRow + 1; // includes header
                int newTotalRows = originalRowCount + rowsToAdd;
                table.Resize(table.StartRow, table.StartColumn, newTotalRows, table.EndColumn - table.StartColumn + 1, true);

                // 8. Recalculate formulas again so the new rows get the IF result
                workbook.CalculateFormula();

                Console.WriteLine("\nAfter adding new rows:");
                PrintTableResults(sheet, table);

                // 9. Save the workbook to verify the result in Excel
                string outputPath = "TableFormulaIfDemo.xlsx";
                workbook.Save(outputPath, SaveFormat.Xlsx);
                Console.WriteLine($"\nWorkbook saved to '{outputPath}'.");
            }
            catch (Exception ex)
            {
                // Report any unexpected error
                Console.WriteLine("An error occurred: " + ex.Message);
                Console.WriteLine(ex.StackTrace);
            }
        }

        /// <param name="sheet">Worksheet that contains the table.</param>
        /// <param name="table">The ListObject representing the table.</param>
        private static void PrintTableResults(Worksheet sheet, ListObject table)
        {
            // Column indexes within the worksheet (zero‑based)
            int valueCol = table.StartColumn;       // Column A
            int resultCol = table.StartColumn + 1;  // Column B

            // Iterate over data rows (skip header row)
            for (int row = table.StartRow + 1; row <= table.EndRow; row++)
            {
                Cell valueCell = sheet.Cells[row, valueCol];
                Cell resultCell = sheet.Cells[row, resultCol];

                Console.WriteLine($"Row {row - table.StartRow}: Value = {valueCell.Value}, Result = {resultCell.StringValue}");
            }
        }
    }
}
