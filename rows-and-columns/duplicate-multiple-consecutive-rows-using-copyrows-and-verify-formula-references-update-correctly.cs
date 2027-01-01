using System;
using Aspose.Cells;

namespace DuplicateRowsDemo
{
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

                // Populate header
                cells["A1"].PutValue("Item");
                cells["B1"].PutValue("Qty");
                cells["C1"].PutValue("Price");
                cells["D1"].PutValue("Total");

                // Row 2 data
                cells["A2"].PutValue("Apple");
                cells["B2"].PutValue(2);
                cells["C2"].PutValue(3);
                cells["D2"].Formula = "=B2*C2";

                // Row 3 data
                cells["A3"].PutValue("Banana");
                cells["B3"].PutValue(5);
                cells["C3"].PutValue(1);
                cells["D3"].Formula = "=B3*C3";

                // Calculate initial formulas
                workbook.CalculateFormula();

                Console.WriteLine("=== Before CopyRows ===");
                PrintRow(cells, 2);
                PrintRow(cells, 3);

                // Duplicate rows 2 and 3 (zero‑based indices 1 and 2) and insert after row 3
                // Since the CopyRows overload with three arguments is unavailable in the referenced version,
                // we manually insert rows and copy cell contents.
                int sourceStartRow = 1;      // Row 2 (zero‑based)
                int rowsToCopy = 2;          // Number of rows to duplicate
                int destinationRow = 4;      // Row 5 (zero‑based) where the first copied row will be placed

                // Insert empty rows at the destination to make space
                worksheet.Cells.InsertRows(destinationRow, rowsToCopy);

                // Copy each row's data, formulas, and style
                for (int i = 0; i < rowsToCopy; i++)
                {
                    for (int col = 0; col < 4; col++) // Assuming 4 columns (A‑D)
                    {
                        Cell srcCell = worksheet.Cells[sourceStartRow + i, col];
                        Cell destCell = worksheet.Cells[destinationRow + i, col];

                        // Copy value or formula
                        if (!string.IsNullOrEmpty(srcCell.Formula))
                            destCell.Formula = srcCell.Formula;
                        else
                            destCell.PutValue(srcCell.Value);

                        // Copy style
                        destCell.SetStyle(srcCell.GetStyle());
                    }
                }

                // Re‑calculate formulas after copying
                workbook.CalculateFormula();

                Console.WriteLine("\n=== After CopyRows ===");
                // Original rows should remain unchanged
                PrintRow(cells, 2);
                PrintRow(cells, 3);
                // Copied rows (now rows 5 and 6)
                PrintRow(cells, 5);
                PrintRow(cells, 6);

                // Verify that the formulas in the copied rows have been updated
                Console.WriteLine("\nFormula verification:");
                Console.WriteLine($"D5 Formula: {cells["D5"].Formula} (expected =B5*C5)");
                Console.WriteLine($"D6 Formula: {cells["D6"].Formula} (expected =B6*C6)");

                // Save the workbook for visual inspection (optional)
                string outputPath = "DuplicatedRows.xlsx";
                workbook.Save(outputPath, SaveFormat.Xlsx);
                Console.WriteLine($"\nWorkbook saved to {outputPath}");
            }
            catch (Exception ex)
            {
                Console.WriteLine($"An error occurred: {ex.Message}");
            }
        }

        /// <summary>
        /// Helper method to print the contents of a specific row (1‑based for readability).
        /// </summary>
        static void PrintRow(Cells cells, int rowNumber)
        {
            // Convert to zero‑based index for cell access
            int rowIdx = rowNumber - 1;
            string item = cells[rowIdx, 0].StringValue;
            string qty = cells[rowIdx, 1].StringValue;
            string price = cells[rowIdx, 2].StringValue;
            string total = cells[rowIdx, 3].StringValue;

            Console.WriteLine($"Row {rowNumber}: Item={item}, Qty={qty}, Price={price}, Total={total}");
        }
    }
}