// Title: How to apply a SUM array formula across multiple worksheets to total each row using Aspose.Cells for .NET (C#)
// Common Searches: Aspose.Cells C# set SUM formula that references a range of worksheets (Sheet1:Sheet3) for each row | C# code to calculate row-wise totals across several sheets with Aspose.Cells | Using Aspose.Cells .NET to add a summary sheet that sums column A from Sheet1 to Sheet3 | Apply a 3‑sheet array formula in Aspose.Cells and evaluate results programmatically | Save workbook after applying cross‑sheet SUM formulas with Aspose.Cells for .NET
// Tags: cross-sheet SUM array formula Aspose.Cells | row-wise aggregation across worksheets C# | summary worksheet generation Aspose.Cells .NET | programmatic formula calculation Aspose.Cells | save workbook as XLSX after formula evaluation Aspose.Cells

using System;
using System.IO;
using Aspose.Cells;

namespace ArrayFormulaAcrossSheetsDemo
{
    // The example creates a workbook with three data sheets, fills column A with sample numbers, adds a Summary sheet, and programmatically assigns a SUM formula (e.g., =SUM(Sheet1:Sheet3!A2)) to cells B2‑B5 to compute row totals across the sheets. It then calculates all formulas, outputs the results, and saves the file as ArrayFormulaAcrossSheets.xlsx.
    class Program
    {
        static void Main(string[] args)
        {
            try
            {
                // Create a new workbook
                Workbook workbook = new Workbook();

                // -----------------------------------------------------------------
                // 1. Prepare source worksheets with sample data
                // -----------------------------------------------------------------
                // Ensure we have at least three worksheets
                while (workbook.Worksheets.Count < 3)
                {
                    workbook.Worksheets.Add();
                }

                // Rename the first three worksheets for clarity
                workbook.Worksheets[0].Name = "Sheet1";
                workbook.Worksheets[1].Name = "Sheet2";
                workbook.Worksheets[2].Name = "Sheet3";

                // Fill column A (rows 2‑5) with different numbers on each sheet
                for (int sheetIdx = 0; sheetIdx < 3; sheetIdx++)
                {
                    Worksheet ws = workbook.Worksheets[sheetIdx];
                    Cells cells = ws.Cells;

                    // Header
                    cells["A1"].PutValue("Value");

                    // Sample data
                    cells["A2"].PutValue(10 + sheetIdx * 1); // 10, 11, 12
                    cells["A3"].PutValue(20 + sheetIdx * 2); // 20, 22, 24
                    cells["A4"].PutValue(30 + sheetIdx * 3); // 30, 33, 36
                    cells["A5"].PutValue(40 + sheetIdx * 4); // 40, 44, 48
                }

                // -----------------------------------------------------------------
                // 2. Add a summary worksheet where the array formula will be placed
                // -----------------------------------------------------------------
                Worksheet summarySheet = workbook.Worksheets.Add("Summary");
                Cells summaryCells = summarySheet.Cells;

                // Header for the summary column
                summaryCells["B1"].PutValue("Row Sum Across Sheets");

                // Apply a normal formula to each cell in B2:B5.
                // Each formula sums the values of column A on the corresponding row across the three sheets.
                for (int row = 2; row <= 5; row++)
                {
                    string formula = $"=SUM(Sheet1:Sheet3!A{row})";
                    summaryCells[$"B{row}"].Formula = formula;
                }

                // -----------------------------------------------------------------
                // 3. Calculate all formulas
                // -----------------------------------------------------------------
                workbook.CalculateFormula();

                // -----------------------------------------------------------------
                // 4. Output the results to the console for verification
                // -----------------------------------------------------------------
                Console.WriteLine("Formula results (Summary!B2:B5):");
                for (int row = 2; row <= 5; row++)
                {
                    Cell resultCell = summaryCells[$"B{row}"];
                    Console.WriteLine($"B{row} = {resultCell.Value}");
                }

                // -----------------------------------------------------------------
                // 5. Save the workbook
                // -----------------------------------------------------------------
                string outFile = "ArrayFormulaAcrossSheets.xlsx";

                // Ensure the directory exists before saving
                string outDir = Path.GetDirectoryName(Path.GetFullPath(outFile));
                if (!string.IsNullOrEmpty(outDir) && !Directory.Exists(outDir))
                {
                    Directory.CreateDirectory(outDir);
                }

                workbook.Save(outFile, SaveFormat.Xlsx);
                Console.WriteLine($"\nWorkbook saved to \"{outFile}\".");
            }
            catch (Exception ex)
            {
                Console.WriteLine($"Error: {ex.Message}");
                Console.WriteLine(ex.StackTrace);
            }
        }
    }
}
