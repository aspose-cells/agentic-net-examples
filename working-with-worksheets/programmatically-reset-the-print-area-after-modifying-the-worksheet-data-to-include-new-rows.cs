using System;
using Aspose.Cells;

namespace ResetPrintAreaDemo
{
    class Program
    {
        static void Main(string[] args)
        {
            try
            {
                // -----------------------------------------------------------------
                // 1. Create a new workbook and get the first worksheet.
                // -----------------------------------------------------------------
                Workbook workbook = new Workbook();
                Worksheet sheet = workbook.Worksheets[0];
                sheet.Name = "DataSheet";

                // -----------------------------------------------------------------
                // 2. Populate initial data (first 5 rows) and set an initial print area.
                // -----------------------------------------------------------------
                // Header
                sheet.Cells["A1"].PutValue("ID");
                sheet.Cells["B1"].PutValue("Name");
                sheet.Cells["C1"].PutValue("Score");

                // Sample rows 2-5
                for (int row = 2; row <= 5; row++)
                {
                    sheet.Cells[$"A{row}"].PutValue(row - 1);                     // ID
                    sheet.Cells[$"B{row}"].PutValue($"Student {row - 1}");      // Name
                    sheet.Cells[$"C{row}"].PutValue(50 + row * 5);               // Score
                }

                // Set the initial print area to cover rows 1-5 (A1:C5)
                sheet.PageSetup.PrintArea = "A1:C5";
                Console.WriteLine($"Initial PrintArea set to: {sheet.PageSetup.PrintArea}");

                // Save the workbook after initial setup (optional, for verification)
                string initialPath = "InitialPrintArea.xlsx";
                workbook.Save(initialPath);
                Console.WriteLine($"Workbook with initial print area saved to '{initialPath}'.");

                // -----------------------------------------------------------------
                // 3. Add new rows (6-10) with additional data.
                // -----------------------------------------------------------------
                for (int row = 6; row <= 10; row++)
                {
                    sheet.Cells[$"A{row}"].PutValue(row - 1);                     // ID
                    sheet.Cells[$"B{row}"].PutValue($"Student {row - 1}");      // Name
                    sheet.Cells[$"C{row}"].PutValue(50 + row * 5);               // Score
                }
                Console.WriteLine("Added new rows 6 through 10.");

                // -----------------------------------------------------------------
                // 4. Reset the print area to include the newly added rows.
                //    The new range should be A1:C10.
                // -----------------------------------------------------------------
                // Option 1: Directly assign a new range string.
                sheet.PageSetup.PrintArea = "A1:C10";

                // Option 2: If you prefer to calculate the used range dynamically:
                // CellArea usedArea = sheet.Cells.MaxDisplayRange;
                // string newPrintArea = $"{CellIndexToName(usedArea.StartRow, usedArea.StartColumn)}:{CellIndexToName(usedArea.EndRow, usedArea.EndColumn)}";
                // sheet.PageSetup.PrintArea = newPrintArea;

                Console.WriteLine($"PrintArea reset to: {sheet.PageSetup.PrintArea}");

                // -----------------------------------------------------------------
                // 5. Save the final workbook.
                // -----------------------------------------------------------------
                string finalPath = "ResetPrintArea.xlsx";
                workbook.Save(finalPath);
                Console.WriteLine($"Final workbook saved to '{finalPath}'.");
            }
            catch (Exception ex)
            {
                // Output any unexpected errors; do not hide failures.
                Console.WriteLine($"Error: {ex.Message}");
                Console.WriteLine(ex.StackTrace);
            }
        }

        // Helper method to convert zero‑based row/column indexes to Excel cell name (e.g., 0,0 -> A1).
        private static string CellIndexToName(int rowIndex, int columnIndex)
        {
            // Convert column index to letters.
            string columnName = "";
            int dividend = columnIndex + 1;
            while (dividend > 0)
            {
                int modulo = (dividend - 1) % 26;
                columnName = Convert.ToChar('A' + modulo) + columnName;
                dividend = (dividend - modulo) / 26;
            }

            // Convert row index to 1‑based row number.
            int rowNumber = rowIndex + 1;
            return $"{columnName}{rowNumber}";
        }
    }
}