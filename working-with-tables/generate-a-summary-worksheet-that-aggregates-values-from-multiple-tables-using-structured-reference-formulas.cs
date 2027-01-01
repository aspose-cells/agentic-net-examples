using System;
using Aspose.Cells;
using Aspose.Cells.Tables;   // Required for ListObject

class Program
{
    static void Main()
    {
        try
        {
            // ------------------------------------------------------------
            // 1. Create a new workbook and add two data worksheets.
            // ------------------------------------------------------------
            Workbook workbook = new Workbook();

            // ---- Worksheet 1: SalesQ1 ----
            Worksheet wsQ1 = workbook.Worksheets[0];
            wsQ1.Name = "SalesQ1";

            wsQ1.Cells["A1"].PutValue("Product");
            wsQ1.Cells["B1"].PutValue("Amount");
            wsQ1.Cells["A2"].PutValue("A");
            wsQ1.Cells["B2"].PutValue(1200);
            wsQ1.Cells["A3"].PutValue("B");
            wsQ1.Cells["B3"].PutValue(800);

            // Convert the range into a structured table (ListObject)
            int q1TableIdx = wsQ1.ListObjects.Add(0, 0, 2, 1, true);
            ListObject q1Table = wsQ1.ListObjects[q1TableIdx];
            // Set the table name (use DisplayName for older API versions)
            q1Table.DisplayName = "Q1Sales";

            // ---- Worksheet 2: SalesQ2 ----
            int wsQ2Idx = workbook.Worksheets.Add();
            Worksheet wsQ2 = workbook.Worksheets[wsQ2Idx];
            wsQ2.Name = "SalesQ2";

            wsQ2.Cells["A1"].PutValue("Product");
            wsQ2.Cells["B1"].PutValue("Amount");
            wsQ2.Cells["A2"].PutValue("A");
            wsQ2.Cells["B2"].PutValue(1500);
            wsQ2.Cells["A3"].PutValue("B");
            wsQ2.Cells["B3"].PutValue(900);

            int q2TableIdx = wsQ2.ListObjects.Add(0, 0, 2, 1, true);
            ListObject q2Table = wsQ2.ListObjects[q2TableIdx];
            q2Table.DisplayName = "Q2Sales";

            // ------------------------------------------------------------
            // 2. Add a summary worksheet that aggregates the tables.
            // ------------------------------------------------------------
            Worksheet summary = workbook.Worksheets.Add("Summary");

            // Header row
            summary.Cells["A1"].PutValue("Quarter");
            summary.Cells["B1"].PutValue("Total Amount");

            // Q1 total using a structured reference formula
            summary.Cells["A2"].PutValue("Q1");
            summary.Cells["B2"].Formula = "=SUM(Q1Sales[Amount])";

            // Q2 total using a structured reference formula
            summary.Cells["A3"].PutValue("Q2");
            summary.Cells["B3"].Formula = "=SUM(Q2Sales[Amount])";

            // Grand total across both tables
            summary.Cells["A4"].PutValue("Grand Total");
            summary.Cells["B4"].Formula = "=SUM(Q1Sales[Amount], Q2Sales[Amount])";

            // ------------------------------------------------------------
            // 3. Calculate all formulas so that values are materialized.
            // ------------------------------------------------------------
            workbook.CalculateFormula();

            // ------------------------------------------------------------
            // 4. Output the aggregated results to the console.
            // ------------------------------------------------------------
            Console.WriteLine("=== Summary Worksheet ===");
            for (int row = 1; row <= 4; row++) // Rows 2‑5 in Excel (zero‑based index)
            {
                string quarter = summary.Cells[row, 0].StringValue;
                string total   = summary.Cells[row, 1].StringValue;
                Console.WriteLine($"{quarter}: {total}");
            }

            // ------------------------------------------------------------
            // 5. Save the workbook to a file.
            // ------------------------------------------------------------
            string outputPath = "SummaryAggregated.xlsx";
            workbook.Save(outputPath, SaveFormat.Xlsx);
            Console.WriteLine($"Workbook saved to \"{outputPath}\"");
        }
        catch (Exception ex)
        {
            // Any unexpected error will be reported here.
            Console.Error.WriteLine($"Error: {ex.Message}");
        }
    }
}