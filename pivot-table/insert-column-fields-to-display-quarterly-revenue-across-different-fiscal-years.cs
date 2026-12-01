// Title: Insert a Yearly Total column and compute quarterly revenue sums with Aspose.Cells for .NET (C#)
// Common Searches: Aspose.Cells C# insert a new column after existing data and apply a SUM formula per row | Generate a quarterly revenue report with fiscal year column using Aspose.Cells .NET | How to auto‑fit all columns and save an Excel workbook as XLSX with Aspose.Cells C# | Create Excel worksheet with fiscal year, Q1‑Q4, and yearly total columns in C# | Add a calculated Yearly Total column to a revenue table using Aspose.Cells formulas
// Tags: insert column Aspose.Cells C# | row total SUM formula Aspose.Cells | auto‑fit worksheet columns Aspose.Cells | save workbook as xlsx Aspose.Cells | quarterly revenue report generation C#

using System;
using Aspose.Cells;

namespace QuarterlyRevenueReport
{
    // The example creates a new workbook, writes fiscal year and quarterly revenue headers, fills sample data for multiple years, inserts a Yearly Total column after Q4, adds a SUM formula to each row to total Q1‑Q4, auto‑fits all columns, and saves the file as QuarterlyRevenueReport.xlsx using Aspose.Cells for .NET.
    class Program
    {
        static void Main(string[] args)
        {
            try
            {
                // Create a new workbook and get the first worksheet
                Workbook workbook = new Workbook();
                Worksheet sheet = workbook.Worksheets[0];
                Cells cells = sheet.Cells;

                // ------------------------------------------------------------
                // 1. Write header row
                // ------------------------------------------------------------
                // Columns: Fiscal Year | Q1 | Q2 | Q3 | Q4
                cells[0, 0].PutValue("Fiscal Year");
                cells[0, 1].PutValue("Q1");
                cells[0, 2].PutValue("Q2");
                cells[0, 3].PutValue("Q3");
                cells[0, 4].PutValue("Q4");

                // ------------------------------------------------------------
                // 2. Fill sample quarterly revenue data for several years
                // ------------------------------------------------------------
                // Row 2 – 2020
                cells[1, 0].PutValue(2020);
                cells[1, 1].PutValue(125000);
                cells[1, 2].PutValue(138000);
                cells[1, 3].PutValue(152000);
                cells[1, 4].PutValue(165000);

                // Row 3 – 2021
                cells[2, 0].PutValue(2021);
                cells[2, 1].PutValue(140000);
                cells[2, 2].PutValue(150000);
                cells[2, 3].PutValue(160000);
                cells[2, 4].PutValue(175000);

                // Row 4 – 2022
                cells[3, 0].PutValue(2022);
                cells[3, 1].PutValue(155000);
                cells[3, 2].PutValue(165000);
                cells[3, 3].PutValue(180000);
                cells[3, 4].PutValue(190000);

                // ------------------------------------------------------------
                // 3. Insert a new column after Q4 to hold the yearly total
                // ------------------------------------------------------------
                // InsertColumn inserts a new column *before* the specified index.
                // To place the new column after the existing Q4 column (index 4),
                // we insert at index 5.
                cells.InsertColumn(5);

                // Set header for the new column
                cells[0, 5].PutValue("Yearly Total");

                // ------------------------------------------------------------
                // 4. Populate the Yearly Total column with a formula that sums Q1‑Q4
                // ------------------------------------------------------------
                // The formula for row i (zero‑based) will be: =SUM(Bi:Ei)
                // B = column index 1, E = column index 4
                for (int row = 1; row <= 3; row++)
                {
                    // Build the address strings for the start and end cells of the sum range
                    string startCell = cells[row, 1].Name; // column B
                    string endCell   = cells[row, 4].Name; // column E
                    cells[row, 5].Formula = $"=SUM({startCell}:{endCell})";
                }

                // ------------------------------------------------------------
                // 5. Auto‑fit all columns for better readability
                // ------------------------------------------------------------
                sheet.AutoFitColumns();

                // ------------------------------------------------------------
                // 6. Save the workbook
                // ------------------------------------------------------------
                string outputPath = "QuarterlyRevenueReport.xlsx";
                workbook.Save(outputPath, SaveFormat.Xlsx);
                Console.WriteLine($"Workbook saved successfully to '{outputPath}'.");
            }
            catch (Exception ex)
            {
                // Do not hide failures – output the full exception details
                Console.WriteLine("An error occurred while generating the quarterly revenue report:");
                Console.WriteLine(ex.ToString());
            }
        }
    }
}
