// Title: Set an IF formula on a ListObject column and dynamically add rows with Aspose.Cells for .NET
// Common Searches: how to assign an IF formula to a table column using Aspose.Cells C# | add rows to an Excel ListObject and expand the table with Aspose.Cells | recalculate workbook formulas after resizing a ListObject in Aspose.Cells .NET | display conditional status values in an Aspose.Cells generated workbook | save workbook after modifying table formulas with Aspose.Cells C#
// Tags: Aspose.Cells set IF formula on ListObject column | Aspose.Cells insert rows into ListObject | Aspose.Cells resize ListObject after row insertion | Aspose.Cells recalculate workbook formulas | Aspose.Cells export table with conditional status

using System;
using System.IO;
using Aspose.Cells;
using Aspose.Cells.Tables;

namespace AsposeCellsTableFormulaIfDemo
{
    // The example creates a new workbook, defines a three‑column ListObject named NumbersTable, applies an IF formula to the Status column ("High" when Number > 10, otherwise "Low"), inserts two additional data rows, resizes the table to include the new rows, forces a full formula recalculation, prints each row's Number, Value, and computed Status, and saves the result as TableFormulaIfDemo.xlsx.
    class Program
    {
        static void Main(string[] args)
        {
            try
            {
                // Create a new workbook and get the first worksheet
                Workbook workbook = new Workbook();
                Worksheet sheet = workbook.Worksheets[0];

                // -------------------------------------------------
                // 1. Populate initial data with a header row
                // -------------------------------------------------
                sheet.Cells["A1"].PutValue("Number");
                sheet.Cells["B1"].PutValue("Value");
                sheet.Cells["C1"].PutValue("Status"); // This column will hold the IF formula

                // Sample data rows
                sheet.Cells["A2"].PutValue(5);
                sheet.Cells["B2"].PutValue(50);

                sheet.Cells["A3"].PutValue(15);
                sheet.Cells["B3"].PutValue(150);

                sheet.Cells["A4"].PutValue(8);
                sheet.Cells["B4"].PutValue(80);

                // -------------------------------------------------
                // 2. Convert the range into a table (ListObject)
                // -------------------------------------------------
                // Range: rows 0‑4 (A1:C5), columns 0‑2 (A‑C)
                int tableIndex = sheet.ListObjects.Add(0, 0, 4, 2, true);
                ListObject table = sheet.ListObjects[tableIndex];
                table.DisplayName = "NumbersTable";
                table.ShowTotals = false;

                // -------------------------------------------------
                // 3. Set the IF formula for the "Status" column
                // -------------------------------------------------
                ListColumn statusColumn = table.ListColumns["Status"];
                // Formula: IF(Number > 10, "High", "Low")
                statusColumn.Formula = "=IF([@Number]>10,\"High\",\"Low\")";

                // -------------------------------------------------
                // 4. Add additional rows to the worksheet and extend the table
                // -------------------------------------------------
                // First new row (after the current table)
                int firstNewRow = table.EndRow + 1;
                sheet.Cells[firstNewRow, table.StartColumn].PutValue(20);      // Number
                sheet.Cells[firstNewRow, table.StartColumn + 1].PutValue(200); // Value

                // Second new row
                int secondNewRow = firstNewRow + 1;
                sheet.Cells[secondNewRow, table.StartColumn].PutValue(9);
                sheet.Cells[secondNewRow, table.StartColumn + 1].PutValue(90);

                // Resize the table to include the new rows
                table.Resize(table.StartRow, table.StartColumn, secondNewRow, table.EndColumn, true);

                // -------------------------------------------------
                // 5. Recalculate all formulas so the new rows get values
                // -------------------------------------------------
                workbook.CalculateFormula();

                // -------------------------------------------------
                // 6. Verify the results by printing the Status column values
                // -------------------------------------------------
                Console.WriteLine("Table rows after applying IF formula:");
                int dataStartRow = table.StartRow + 1; // first data row (skip header)
                int statusColIndex = table.StartColumn + 2; // "Status" column (C)

                int dataRowCount = table.EndRow - table.StartRow; // number of data rows
                for (int i = 0; i < dataRowCount; i++)
                {
                    int currentRow = dataStartRow + i;
                    string number = sheet.Cells[currentRow, table.StartColumn].StringValue;
                    string value = sheet.Cells[currentRow, table.StartColumn + 1].StringValue;
                    string status = sheet.Cells[currentRow, statusColIndex].StringValue;
                    Console.WriteLine($"Row {i + 1}: Number={number}, Value={value}, Status={status}");
                }

                // -------------------------------------------------
                // 7. Save the workbook to a file for visual inspection
                // -------------------------------------------------
                string outputPath = Path.Combine(Environment.CurrentDirectory, "TableFormulaIfDemo.xlsx");
                workbook.Save(outputPath, SaveFormat.Xlsx);
                Console.WriteLine($"\nWorkbook saved to: {outputPath}");
            }
            catch (Exception ex)
            {
                // Report any errors clearly
                Console.WriteLine("An error occurred:");
                Console.WriteLine(ex.Message);
                Console.WriteLine(ex.StackTrace);
            }
        }
    }
}
