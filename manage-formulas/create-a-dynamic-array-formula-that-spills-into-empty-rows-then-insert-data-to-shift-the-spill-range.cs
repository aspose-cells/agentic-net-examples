// Title: Insert a SORT dynamic array formula that spills into rows and refresh it after adding a source row using Aspose.Cells for .NET
// Common Searches: Aspose.Cells C# set dynamic array formula with SORT that spills into adjacent rows | Refresh dynamic array spill range after inserting a row with Aspose.Cells .NET | How to use SetDynamicArrayFormula and RefreshDynamicArrayFormulas together in C# | Programmatically shift source data and recalculate dynamic array formulas in Aspose.Cells | Save workbook after updating dynamic array spill using Aspose.Cells for .NET
// Tags: SetDynamicArrayFormula SORT Aspose.Cells | RefreshDynamicArrayFormulas after inserting rows | dynamic array spill range management C# | insert rows shifting source data Aspose.Cells | calculate and save workbook with dynamic arrays

using System;
using Aspose.Cells;

namespace DynamicArraySpillDemo
{
    // Shows how to create a workbook, populate source data, apply a SORT dynamic array formula that spills into multiple rows using SetDynamicArrayFormula, insert a new row to shift the source range, refresh the dynamic array formulas with RefreshDynamicArrayFormulas, recalculate, and save the resulting file.
    class Program
    {
        static void Main(string[] args)
        {
            try
            {
                // Initialize a new workbook and get the first worksheet
                Workbook workbook = new Workbook();
                Worksheet sheet = workbook.Worksheets[0];

                // ------------------------------------------------------------
                // Step 1: Populate source data that the dynamic array will use
                // ------------------------------------------------------------
                sheet.Cells["A1"].PutValue("Source");
                sheet.Cells["A2"].PutValue("Apple");
                sheet.Cells["A3"].PutValue("Banana");
                sheet.Cells["A4"].PutValue("Cherry");

                // ------------------------------------------------------------
                // Step 2: Insert a dynamic array formula that spills into empty rows
                // ------------------------------------------------------------
                FormulaParseOptions parseOptions = new FormulaParseOptions();
                sheet.Cells["B2"].SetDynamicArrayFormula("=SORT(A2:A4)", parseOptions, true);

                // Force calculation of the dynamic array so we can read the spill values
                workbook.CalculateFormula();

                Console.WriteLine("=== Initial spill values (B2:B4) ===");
                PrintSpillRange(sheet, "B2", 3);

                // ------------------------------------------------------------
                // Step 3: Insert a new row above the source data to shift the range
                // ------------------------------------------------------------
                sheet.Cells.InsertRows(1, 1); // Insert at zero‑based row index 1
                sheet.Cells["A2"].PutValue("Date");

                // ------------------------------------------------------------
                // Step 4: Refresh dynamic array formulas to recalculate the spill range
                // ------------------------------------------------------------
                workbook.RefreshDynamicArrayFormulas(true);
                workbook.CalculateFormula();

                Console.WriteLine("\n=== After inserting a row and refreshing ===");
                PrintSpillRange(sheet, "B2", 5);

                // ------------------------------------------------------------
                // Step 5: Save the workbook for visual verification
                // ------------------------------------------------------------
                string outputPath = "DynamicArraySpillDemo.xlsx";
                workbook.Save(outputPath, SaveFormat.Xlsx);
                Console.WriteLine($"\nWorkbook saved to '{outputPath}'.");
            }
            catch (Exception ex)
            {
                Console.WriteLine($"Error: {ex.Message}");
            }
        }

        /// <param name="sheet">Worksheet containing the data.</param>
        /// <param name="startCellName">Top‑left cell of the spill (e.g., "B2").</param>
        /// <param name="rowCount">Number of rows to display.</param>
        private static void PrintSpillRange(Worksheet sheet, string startCellName, int rowCount)
        {
            // Convert the start cell name to row/column indexes
            Cell startCell = sheet.Cells[startCellName];
            int startRow = startCell.Row;
            int startColumn = startCell.Column;

            for (int i = 0; i < rowCount; i++)
            {
                Cell cell = sheet.Cells[startRow + i, startColumn];

                // Stop when the cell is empty (null or contains no value)
                if (cell == null || cell.Type == CellValueType.IsNull)
                {
                    break;
                }

                // Use the cell's Name property to get its address (e.g., "B2")
                Console.WriteLine($"{cell.Name}: {cell.StringValue}");
            }
        }
    }
}
