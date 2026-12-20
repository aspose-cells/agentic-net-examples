// Title: Map quarterly results to a pre‑formatted financial statement using Aspose.Cells Range in C#
// Common Searches: how to fill an Excel range with a list of objects using Aspose.Cells C# | using Aspose.Cells Range to create a financial statement with formulas | populate revenue and cost columns from a collection and calculate profit in Aspose.Cells | add totals row with SUM formulas in an Aspose.Cells workbook C# | auto‑fit columns and style header in Aspose.Cells financial report
// Tags: Aspose.Cells Range data population | C# map collection to Excel worksheet | financial statement layout with formulas | profit calculation using cell formulas Aspose.Cells | totals row SUM formula Aspose.Cells

using System;
using System.Collections.Generic;
using System.Drawing;
using Aspose.Cells;
using AsposeRange = Aspose.Cells.Range;

namespace FinancialStatementMapping
{
    // The example creates a workbook, defines a header, and uses an Aspose.Cells Range to populate Revenue and Cost values from a List<QuarterlyResult>. Profit is set with a formula (Revenue‑Cost), a totals row with SUM formulas is added, header and totals rows are styled, columns are auto‑fitted, formulas are calculated, and the file is saved as FinancialStatement.xlsx.
    class Program
    {
        static void Main(string[] args)
        {
            try
            {
                // -----------------------------------------------------------------
                // 1. Prepare the source data – a collection of quarterly results.
                // -----------------------------------------------------------------
                var quarterlyResults = new List<QuarterlyResult>
                {
                    new QuarterlyResult { Quarter = "Q1", Revenue = 125000, Cost =  82000 },
                    new QuarterlyResult { Quarter = "Q2", Revenue = 138500, Cost =  91000 },
                    new QuarterlyResult { Quarter = "Q3", Revenue = 149200, Cost =  97000 },
                    new QuarterlyResult { Quarter = "Q4", Revenue = 162300, Cost = 102500 }
                };

                // -----------------------------------------------------------------
                // 2. Create a new workbook and get the first worksheet.
                // -----------------------------------------------------------------
                var workbook = new Workbook();
                var sheet = workbook.Worksheets[0];
                var cells = sheet.Cells;

                // -----------------------------------------------------------------
                // 3. Build a pre‑formatted financial statement layout.
                // -----------------------------------------------------------------
                // Header row
                cells["A1"].PutValue("Quarter");
                cells["B1"].PutValue("Revenue");
                cells["C1"].PutValue("Cost");
                cells["D1"].PutValue("Profit");

                // Apply simple styling to the header
                var headerStyle = workbook.CreateStyle();
                headerStyle.Font.IsBold = true;
                headerStyle.ForegroundColor = Color.LightGray;
                headerStyle.Pattern = BackgroundType.Solid;
                var headerFlag = new StyleFlag { Font = true, CellShading = true };
                for (int col = 0; col <= 3; col++)
                {
                    cells[0, col].SetStyle(headerStyle, headerFlag);
                }

                // -----------------------------------------------------------------
                // 4. Map the collection into the worksheet using a Range object.
                // -----------------------------------------------------------------
                // Fill the Quarter names (column A, rows 2‑5)
                for (int i = 0; i < quarterlyResults.Count; i++)
                {
                    cells[i + 1, 0].PutValue(quarterlyResults[i].Quarter);
                }

                // Define a Range that covers the numeric data area (Revenue, Cost, Profit)
                // Starting cell: B2 (row index 1, column index 1)
                // Size: 4 rows × 3 columns
                AsposeRange dataRange = cells.CreateRange(1, 1, quarterlyResults.Count, 3);

                // Populate Revenue and Cost; Profit will be calculated via formula later.
                for (int row = 0; row < quarterlyResults.Count; row++)
                {
                    dataRange[row, 0].PutValue(quarterlyResults[row].Revenue); // Revenue column (B)
                    dataRange[row, 1].PutValue(quarterlyResults[row].Cost);    // Cost column (C)

                    // Profit = Revenue - Cost (set as a formula so it updates automatically)
                    string profitFormula = $"=B{row + 2}-C{row + 2}";
                    dataRange[row, 2].Formula = profitFormula;                // Profit column (D)
                }

                // -----------------------------------------------------------------
                // 5. Add a totals row below the data.
                // -----------------------------------------------------------------
                int totalsRowIndex = quarterlyResults.Count + 1; // zero‑based index (row after last quarter)
                cells[totalsRowIndex, 0].PutValue("Total");

                // Sum formulas for Revenue, Cost, Profit
                cells[totalsRowIndex, 1].Formula = $"=SUM(B2:B{totalsRowIndex})";
                cells[totalsRowIndex, 2].Formula = $"=SUM(C2:C{totalsRowIndex})";
                cells[totalsRowIndex, 3].Formula = $"=SUM(D2:D{totalsRowIndex})";

                // Apply bold style to totals row
                var totalStyle = workbook.CreateStyle();
                totalStyle.Font.IsBold = true;
                var totalFlag = new StyleFlag { Font = true };
                for (int col = 0; col <= 3; col++)
                {
                    cells[totalsRowIndex, col].SetStyle(totalStyle, totalFlag);
                }

                // -----------------------------------------------------------------
                // 6. Auto‑fit columns for better readability.
                // -----------------------------------------------------------------
                sheet.AutoFitColumns();

                // -----------------------------------------------------------------
                // 7. Calculate all formulas and save the workbook.
                // -----------------------------------------------------------------
                workbook.CalculateFormula();

                string outputPath = "FinancialStatement.xlsx";
                workbook.Save(outputPath, SaveFormat.Xlsx);
                Console.WriteLine($"Workbook successfully saved to '{outputPath}'.");
            }
            catch (Exception ex)
            {
                Console.WriteLine($"An error occurred: {ex.Message}");
                throw;
            }
        }

        // Simple DTO to hold quarterly data.
        private class QuarterlyResult
        {
            public string? Quarter { get; set; }
            public double Revenue { get; set; }
            public double Cost { get; set; }
        }
    }
}
