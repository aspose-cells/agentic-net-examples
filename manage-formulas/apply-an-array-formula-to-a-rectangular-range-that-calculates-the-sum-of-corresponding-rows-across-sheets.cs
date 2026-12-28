using System;
using Aspose.Cells;

namespace ArrayFormulaDemo
{
    class Program
    {
        static void Main(string[] args)
        {
            try
            {
                // Create a new workbook
                Workbook workbook = new Workbook();

                // -----------------------------------------------------------------
                // 1. Prepare source worksheets (Sheet1, Sheet2, Sheet3) with data
                // -----------------------------------------------------------------
                string[] sheetNames = { "Sheet1", "Sheet2", "Sheet3" };
                int dataRows = 4; // Number of rows with data (A2:A5)

                for (int i = 0; i < sheetNames.Length; i++)
                {
                    // Add a new worksheet (the first worksheet already exists)
                    Worksheet ws = i == 0 ? workbook.Worksheets[0] : workbook.Worksheets.Add(sheetNames[i]);
                    ws.Name = sheetNames[i];

                    // Fill column A with sample numbers
                    for (int r = 0; r < dataRows; r++)
                    {
                        // Row index in Aspose.Cells is zero‑based, so A2 is row 1
                        ws.Cells[r + 1, 0].PutValue((i + 1) * (r + 1)); // simple pattern: sheetIndex * rowNumber
                    }
                }

                // -----------------------------------------------------------------
                // 2. Add a summary worksheet where the array formula will be placed
                // -----------------------------------------------------------------
                Worksheet summary = workbook.Worksheets.Add("Summary");
                summary.Cells[0, 0].PutValue("Row");                     // Header for row numbers
                summary.Cells[0, 1].PutValue("Sum Across Sheets");      // Header for results

                // Fill column A of the summary sheet with row numbers (optional, just for display)
                for (int r = 0; r < dataRows; r++)
                {
                    summary.Cells[r + 1, 0].PutValue(r + 2); // 2,3,4,5 corresponding to Excel rows 2‑5
                }

                // -----------------------------------------------------------------
                // 3. Apply an array formula to the rectangular range B2:B5
                //    The formula adds the values of the same row from Sheet1, Sheet2 and Sheet3
                // -----------------------------------------------------------------
                int startRow = 1;   // B2 -> row index 1 (zero‑based)
                int startCol = 1;   // column B -> index 1
                int totalRows = dataRows; // 4 rows (B2:B5)

                // Build the array formula string
                string arrayFormula = "=Sheet1!A2:A5+Sheet2!A2:A5+Sheet3!A2:A5";

                // Apply the array formula to the top‑left cell.
                // Aspose.Cells older versions use PutArrayFormula; newer versions expose the Formula property.
                // Using the Formula property ensures compilation across versions.
                Cell topLeft = summary.Cells[startRow, startCol];
                topLeft.Formula = arrayFormula;

                // -----------------------------------------------------------------
                // 4. Calculate all formulas so that the results become available
                // -----------------------------------------------------------------
                workbook.CalculateFormula();

                // -----------------------------------------------------------------
                // 5. Output the results to the console
                // -----------------------------------------------------------------
                Console.WriteLine("Array formula results on the 'Summary' sheet:");
                for (int r = 0; r < dataRows; r++)
                {
                    int excelRow = r + 2; // for display (Excel rows start at 1)
                    double sum = summary.Cells[r + 1, 1].DoubleValue;
                    Console.WriteLine($"Row {excelRow}: {sum}");
                }

                // -----------------------------------------------------------------
                // 6. Save the workbook to verify the result in Excel (optional)
                // -----------------------------------------------------------------
                string outFile = "ArrayFormulaAcrossSheets.xlsx";
                workbook.Save(outFile, SaveFormat.Xlsx);
                Console.WriteLine($"\nWorkbook saved as '{outFile}'.");
            }
            catch (Exception ex)
            {
                Console.WriteLine($"Error: {ex.Message}");
            }
        }
    }
}