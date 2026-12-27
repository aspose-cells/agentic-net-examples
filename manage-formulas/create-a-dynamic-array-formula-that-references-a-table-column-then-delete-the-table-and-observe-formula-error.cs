using System;
using Aspose.Cells;
using Aspose.Cells.Tables;

namespace DynamicArrayFormulaDemo
{
    class Program
    {
        static void Main(string[] args)
        {
            // Create a new workbook and get the first worksheet
            Workbook workbook = new Workbook();
            Worksheet sheet = workbook.Worksheets[0];

            // Populate sample data (including header row) in A1:B5
            sheet.Cells["A1"].PutValue("Column1");
            sheet.Cells["B1"].PutValue("Column2");
            sheet.Cells["A2"].PutValue(10);
            sheet.Cells["B2"].PutValue(5);
            sheet.Cells["A3"].PutValue(20);
            sheet.Cells["B3"].PutValue(15);
            sheet.Cells["A4"].PutValue(30);
            sheet.Cells["B4"].PutValue(25);
            sheet.Cells["A5"].PutValue(40);
            sheet.Cells["B5"].PutValue(35);

            // Add a table (ListObject) covering the data range A1:B5
            // The table will be named "MyTable"
            int tableIndex = sheet.ListObjects.Add(0, 0, 4, 1, true);
            ListObject table = sheet.ListObjects[tableIndex];
            table.DisplayName = "MyTable";

            // Set a dynamic array formula that references a column of the table.
            // Example: SORT the values in Column1.
            // The formula will spill into the cells D1, D2, ...
            Cell formulaCell = sheet.Cells["D1"];
            string dynamicFormula = "=SORT(MyTable[Column1])";
            // SetDynamicArrayFormula(string formula, FormulaParseOptions options, bool calculate)
            formulaCell.SetDynamicArrayFormula(dynamicFormula, new FormulaParseOptions(), true);

            // At this point the formula is calculated and the spill range is populated.
            Console.WriteLine("=== After setting dynamic array formula ===");
            PrintSpillRange(sheet, "D", 1, 10);

            // Save the workbook before deleting the table (optional, for inspection)
            workbook.Save("DynamicArray_BeforeTableDeletion.xlsx");

            // Delete the table (ListObject). This should break the reference used by the formula.
            sheet.ListObjects.RemoveAt(tableIndex);

            // Refresh dynamic array formulas so that the workbook updates the spilled cells.
            // The 'calculate' flag is true to recalculate the formulas after the reference change.
            workbook.RefreshDynamicArrayFormulas(true);

            // Output the formula and the first cell of the spill range after deletion.
            Console.WriteLine("\n=== After deleting the table ===");
            Console.WriteLine($"Formula in D1: {formulaCell.Formula}");
            Console.WriteLine($"Value in D1: {formulaCell.Value}");

            // Print the spill range again to see the error values (#REF!)
            PrintSpillRange(sheet, "D", 1, 10);

            // Save the final workbook to observe the error in Excel.
            workbook.Save("DynamicArray_AfterTableDeletion.xlsx");

            Console.WriteLine("\nDemo completed. Check the generated Excel files for details.");
        }

        /// <summary>
        /// Helper method to print values of a vertical spill range starting at a given column and row.
        /// Stops when it encounters an empty cell or reaches maxRows.
        /// </summary>
        static void PrintSpillRange(Worksheet sheet, string columnLetter, int startRow, int maxRows)
        {
            for (int i = 0; i < maxRows; i++)
            {
                string address = $"{columnLetter}{startRow + i}";
                Cell cell = sheet.Cells[address];
                if (cell == null || (cell.Value == null && string.IsNullOrEmpty(cell.Formula)))
                {
                    // Assume spill range ended
                    break;
                }

                string display = cell.IsFormula ? $"Formula: {cell.Formula}" : "Value";
                Console.WriteLine($"{address}: {cell.Value} ({display})");
            }
        }
    }
}