// Title: Using Worksheet.Calculate to force formula recalculation after deleting rows or columns with Aspose.Cells in C#
// Common Searches: Aspose.Cells recalculate formulas after deleting a row in C# | C# delete a column and force worksheet calculation using Aspose.Cells | How to update SUM formula after removing rows with Aspose.Cells | Worksheet.Calculate example after structural changes in an Excel workbook | Force worksheet recalculation after column removal in Aspose.Cells .NET
// Tags: recalculate formulas after row deletion Aspose.Cells | force worksheet calculation after column removal C# | Worksheet.Calculate usage with Excel file format Xlsx | update aggregate formulas after structural changes Aspose.Cells | delete row then recalc workbook Aspose.Cells

using System;
using System.IO;
using Aspose.Cells;

namespace WorksheetCalculateDemo
{
    // The example creates a workbook, populates it with data and formulas, deletes a specific data row and then a column, invokes Worksheet.Calculate (via Workbook.CalculateFormula) after each deletion to refresh all formulas, prints the current sheet values, and saves the final file as WorksheetCalculateAfterDeletions.xlsx.
    class Program
    {
        static void Main(string[] args)
        {
            try
            {
                // -----------------------------------------------------------------
                // 1. Create a new workbook and get the first worksheet
                // -----------------------------------------------------------------
                Workbook workbook = new Workbook();
                Worksheet sheet = workbook.Worksheets[0];

                // -----------------------------------------------------------------
                // 2. Populate sample data and formulas
                // -----------------------------------------------------------------
                // Header row
                sheet.Cells["A1"].PutValue("Item");
                sheet.Cells["B1"].PutValue("Quantity");
                sheet.Cells["C1"].PutValue("Unit Price");
                sheet.Cells["D1"].PutValue("Total");

                // Data rows
                sheet.Cells["A2"].PutValue("Apple");
                sheet.Cells["B2"].PutValue(10);
                sheet.Cells["C2"].PutValue(0.5);
                sheet.Cells["D2"].Formula = "=B2*C2";

                sheet.Cells["A3"].PutValue("Banana");
                sheet.Cells["B3"].PutValue(5);
                sheet.Cells["C3"].PutValue(0.3);
                sheet.Cells["D3"].Formula = "=B3*C3";

                sheet.Cells["A4"].PutValue("Cherry");
                sheet.Cells["B4"].PutValue(20);
                sheet.Cells["C4"].PutValue(0.2);
                sheet.Cells["D4"].Formula = "=B4*C4";

                // Grand total formula (will be affected by deletions)
                sheet.Cells["D5"].Formula = "=SUM(D2:D4)";

                // Initial calculation
                workbook.CalculateFormula();
                Console.WriteLine("Initial calculation completed.");
                PrintSheetValues(sheet);

                // -----------------------------------------------------------------
                // 3. Delete the second data row (originally row 3, index 2 after header)
                // -----------------------------------------------------------------
                Console.WriteLine("\nDeleting row 3 (Banana)...");
                sheet.Cells.DeleteRow(2); // Zero‑based index; deletes row 3 in Excel
                workbook.CalculateFormula(); // Recalculate after deletion
                Console.WriteLine("Recalculation after row deletion completed.");
                PrintSheetValues(sheet);

                // -----------------------------------------------------------------
                // 4. Delete the second column (Quantity column)
                // -----------------------------------------------------------------
                Console.WriteLine("\nDeleting column B (Quantity)...");
                sheet.Cells.DeleteColumn(1); // Zero‑based index; deletes column B
                workbook.CalculateFormula(); // Recalculate after column deletion
                Console.WriteLine("Recalculation after column deletion completed.");
                PrintSheetValues(sheet);

                // -----------------------------------------------------------------
                // 5. Save the final workbook
                // -----------------------------------------------------------------
                string outputPath = "WorksheetCalculateAfterDeletions.xlsx";

                // Ensure the directory exists before saving
                string outputDir = Path.GetDirectoryName(Path.GetFullPath(outputPath));
                if (!Directory.Exists(outputDir))
                {
                    Directory.CreateDirectory(outputDir);
                }

                workbook.Save(outputPath, SaveFormat.Xlsx);
                Console.WriteLine($"\nWorkbook saved to '{outputPath}'.");
            }
            catch (Exception ex)
            {
                Console.WriteLine("An error occurred: " + ex.Message);
                Console.WriteLine(ex.StackTrace);
            }
        }

        /// <param name="sheet">Worksheet to read from.</param>
        private static void PrintSheetValues(Worksheet sheet)
        {
            try
            {
                Console.WriteLine("Current sheet values:");

                // Determine the used range based on the last non‑empty row/column
                int maxRow = sheet.Cells.MaxDataRow;
                int maxCol = sheet.Cells.MaxDataColumn;

                for (int row = 0; row <= maxRow; row++)
                {
                    for (int col = 0; col <= maxCol; col++)
                    {
                        Cell cell = sheet.Cells[row, col];
                        string display = cell.IsFormula ? cell.Value?.ToString() ?? "" : cell.StringValue;
                        Console.Write($"{display}\t");
                    }
                    Console.WriteLine();
                }
            }
            catch (Exception ex)
            {
                Console.WriteLine("Error while printing sheet values: " + ex.Message);
            }
        }
    }
}
