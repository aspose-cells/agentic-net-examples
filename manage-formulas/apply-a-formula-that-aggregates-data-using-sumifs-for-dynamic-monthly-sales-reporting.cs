using System;
using System.IO;
using Aspose.Cells;

class Program
{
    static void Main()
    {
        try
        {
            // -----------------------------------------------------------------
            // 1. Create a new workbook and add a worksheet for raw sales data.
            // -----------------------------------------------------------------
            Workbook workbook = new Workbook();
            Worksheet dataSheet = workbook.Worksheets[0];
            dataSheet.Name = "SalesData";

            Cells dataCells = dataSheet.Cells;
            // Header row
            dataCells["A1"].PutValue("Date");
            dataCells["B1"].PutValue("Sales");

            // Create a style for date formatting (Excel number format 14)
            Style dateStyle = workbook.CreateStyle();
            dateStyle.Number = 14;

            // -----------------------------------------------------------------
            // 2. Populate sample sales data (90 days spanning Jan‑Mar 2023).
            // -----------------------------------------------------------------
            DateTime startDate = new DateTime(2023, 1, 1);
            Random rnd = new Random();
            int currentRow = 1; // zero‑based index; row 1 is the first data row (A2)

            for (int i = 0; i < 90; i++)
            {
                // Date column
                Cell dateCell = dataCells[currentRow, 0];
                dateCell.PutValue(startDate.AddDays(i));
                dateCell.SetStyle(dateStyle); // apply date format

                // Sales column (random value between 100 and 1000)
                dataCells[currentRow, 1].PutValue(rnd.Next(100, 1000));

                currentRow++;
            }

            // Remember the last row index for range definitions (Excel rows are 1‑based)
            int lastDataRow = currentRow; // e.g., 91 (since we started at 1)

            // -----------------------------------------------------------------
            // 3. Create a second worksheet that will hold the monthly summary.
            // -----------------------------------------------------------------
            Worksheet summarySheet = workbook.Worksheets[workbook.Worksheets.Add()];
            summarySheet.Name = "MonthlySummary";

            Cells sumCells = summarySheet.Cells;
            sumCells["A1"].PutValue("Month");
            sumCells["B1"].PutValue("Total Sales");

            // Define the months we want to report on
            DateTime[] months = new DateTime[]
            {
                new DateTime(2023, 1, 1),
                new DateTime(2023, 2, 1),
                new DateTime(2023, 3, 1)
            };

            // -----------------------------------------------------------------
            // 4. For each month, write a SUMIFS formula that aggregates sales.
            // -----------------------------------------------------------------
            for (int i = 0; i < months.Length; i++)
            {
                int rowIndex = i + 1; // start from row 2 (A2, B2)

                // Write month label (e.g., "2023-01")
                sumCells[rowIndex, 0].PutValue(months[i].ToString("yyyy-MM"));

                // Build the SUMIFS formula:
                // =SUMIFS(SalesData!$B$2:$B$<last>, SalesData!$A$2:$A$<last>, ">=Start", SalesData!$A$2:$A$<last>, "<=End")
                string salesRange = $"SalesData!$B$2:$B${lastDataRow}";
                string dateRange = $"SalesData!$A$2:$A${lastDataRow}";
                string start = months[i].ToString("yyyy-MM-dd");
                string end = months[i].AddMonths(1).AddDays(-1).ToString("yyyy-MM-dd");

                string formula = $"=SUMIFS({salesRange}, {dateRange}, \">={start}\", {dateRange}, \"<={end}\")";

                sumCells[rowIndex, 1].Formula = formula;
            }

            // -----------------------------------------------------------------
            // 5. Calculate all formulas in the workbook.
            // -----------------------------------------------------------------
            workbook.CalculateFormula();

            // -----------------------------------------------------------------
            // 6. Save the workbook to disk (ensure directory exists).
            // -----------------------------------------------------------------
            string outputPath = "MonthlySalesReport.xlsx";
            string outputDir = Path.GetDirectoryName(outputPath);
            if (!string.IsNullOrEmpty(outputDir) && !Directory.Exists(outputDir))
            {
                Directory.CreateDirectory(outputDir);
            }

            workbook.Save(outputPath, SaveFormat.Xlsx);
            Console.WriteLine($"Workbook successfully saved to '{outputPath}'.");
        }
        catch (Exception ex)
        {
            // Any unexpected error will be reported to the console.
            Console.Error.WriteLine($"Error: {ex.Message}");
        }
    }
}