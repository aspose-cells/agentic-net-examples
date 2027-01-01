// Title: Insert quarterly revenue columns and a total column with SUM formula in an Excel worksheet using Aspose.Cells for .NET (C#)
// Common Searches: Aspose.Cells C# insert multiple columns after a specific column | Add quarterly revenue headers to an Excel sheet with Aspose.Cells | Set SUM formula for a total column using Aspose.Cells in .NET | Auto‑fit columns after populating data with Aspose.Cells C# | Create a fiscal year revenue table in Excel via Aspose.Cells for .NET
// Tags: insert multiple columns after fiscal year Aspose.Cells | populate quarterly revenue values Aspose.Cells | add total column with SUM formula Aspose.Cells | auto-fit all worksheet columns Aspose.Cells | create fiscal year worksheet Aspose.Cells

using System;
using System.IO;
using Aspose.Cells;

namespace QuarterlyRevenueDemo
{
    // The C# program creates a new workbook, adds a Fiscal Year column, inserts four columns for Q1‑Q4, sets quarter headers, fills sample revenue data, inserts a Total column with a SUM formula for each fiscal year, auto‑fits all columns, and saves the file as QuarterlyRevenue.xlsx using Aspose.Cells for .NET.
    class Program
    {
        static void Main(string[] args)
        {
            // Path to the output workbook
            string outputPath = Path.Combine(Directory.GetCurrentDirectory(), "QuarterlyRevenue.xlsx");

            try
            {
                // ------------------------------------------------------------
                // 1. Create a new workbook and get the first worksheet
                // ------------------------------------------------------------
                Workbook workbook = new Workbook();
                Worksheet sheet = workbook.Worksheets[0];
                sheet.Name = "Revenue";

                // ------------------------------------------------------------
                // 2. Prepare initial data (Fiscal Year column only)
                // ------------------------------------------------------------
                // Header for Fiscal Year
                sheet.Cells["A1"].PutValue("Fiscal Year");

                // Sample fiscal years
                sheet.Cells["A2"].PutValue("FY 2020");
                sheet.Cells["A3"].PutValue("FY 2021");
                sheet.Cells["A4"].PutValue("FY 2022");

                // ------------------------------------------------------------
                // 3. Insert columns for each quarter (Q1‑Q4) after the Fiscal Year column
                // ------------------------------------------------------------
                // Insert four columns starting at index 1 (i.e., after column A)
                // InsertColumn shifts existing columns to the right.
                for (int i = 0; i < 4; i++)
                {
                    sheet.Cells.InsertColumn(1); // index is zero‑based
                }

                // After insertion the layout is:
                // A: Fiscal Year, B: Q1, C: Q2, D: Q3, E: Q4, F: (originally empty)

                // ------------------------------------------------------------
                // 4. Populate quarter headers
                // ------------------------------------------------------------
                sheet.Cells["B1"].PutValue("Q1 Revenue");
                sheet.Cells["C1"].PutValue("Q2 Revenue");
                sheet.Cells["D1"].PutValue("Q3 Revenue");
                sheet.Cells["E1"].PutValue("Q4 Revenue");

                // ------------------------------------------------------------
                // 5. Fill sample revenue data
                // ------------------------------------------------------------
                // FY 2020
                sheet.Cells["B2"].PutValue(125000);
                sheet.Cells["C2"].PutValue(138000);
                sheet.Cells["D2"].PutValue(142500);
                sheet.Cells["E2"].PutValue(150000);

                // FY 2021
                sheet.Cells["B3"].PutValue(132000);
                sheet.Cells["C3"].PutValue(145500);
                sheet.Cells["D3"].PutValue(149000);
                sheet.Cells["E3"].PutValue(160000);

                // FY 2022
                sheet.Cells["B4"].PutValue(140000);
                sheet.Cells["C4"].PutValue(152000);
                sheet.Cells["D4"].PutValue(158000);
                sheet.Cells["E4"].PutValue(170000);

                // ------------------------------------------------------------
                // 6. Add a Total column after Q4 to sum the quarters
                // ------------------------------------------------------------
                sheet.Cells.InsertColumn(5); // Insert at index 5 (zero‑based) => column F becomes Total
                sheet.Cells["F1"].PutValue("Total");

                // Set formulas for total per fiscal year
                for (int row = 2; row <= 4; row++)
                {
                    // Formula: =SUM(Bx:Ex) where x is the current row number
                    string formula = $"=SUM(B{row}:E{row})";
                    sheet.Cells[row - 1, 5].Formula = formula; // column index 5 = F
                }

                // ------------------------------------------------------------
                // 7. Auto‑fit all columns for better readability
                // ------------------------------------------------------------
                sheet.AutoFitColumns();

                // ------------------------------------------------------------
                // 8. Save the workbook
                // ------------------------------------------------------------
                workbook.Save(outputPath, SaveFormat.Xlsx);
                Console.WriteLine($"Workbook successfully saved to: {outputPath}");
            }
            catch (Exception ex)
            {
                // Report any unexpected errors
                Console.Error.WriteLine("An error occurred while generating the workbook:");
                Console.Error.WriteLine(ex.Message);
                Console.Error.WriteLine(ex.StackTrace);
            }
        }
    }
}
