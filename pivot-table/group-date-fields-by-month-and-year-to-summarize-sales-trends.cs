using System;
using System.Data;
using System.Linq;
using Aspose.Cells;

namespace SalesTrendSummary
{
    class Program
    {
        static void Main(string[] args)
        {
            // Input and output file paths
            string inputPath = "SalesData.xlsx";
            string outputPath = "SalesTrendSummary.xlsx";

            try
            {
                // Load the workbook containing raw sales data
                Workbook workbook = new Workbook(inputPath);
                Worksheet dataSheet = workbook.Worksheets[0]; // Assume first sheet has the data

                // Export the data range to a DataTable.
                // Adjust the range as needed; here we assume data starts at A1 with headers.
                Cells cells = dataSheet.Cells;
                int maxRow = cells.MaxDataRow;
                int maxColumn = cells.MaxDataColumn;

                // Export including column names (first row)
                DataTable dt = cells.ExportDataTable(0, 0, maxRow + 1, maxColumn + 1, true);

                // Validate required columns
                if (!dt.Columns.Contains("Date") || !dt.Columns.Contains("Sales"))
                {
                    Console.WriteLine("Error: Input sheet must contain 'Date' and 'Sales' columns.");
                    return;
                }

                // Perform grouping by Year and Month
                var summary = dt.AsEnumerable()
                    .Select(row => new
                    {
                        Date = row.Field<DateTime>("Date"),
                        Sales = Convert.ToDecimal(row["Sales"])
                    })
                    .GroupBy(x => new { x.Date.Year, x.Date.Month })
                    .Select(g => new
                    {
                        Year = g.Key.Year,
                        Month = g.Key.Month,
                        TotalSales = g.Sum(x => x.Sales)
                    })
                    .OrderBy(x => x.Year)
                    .ThenBy(x => x.Month)
                    .ToList();

                // Add a new worksheet for the summary
                Worksheet summarySheet = workbook.Worksheets[workbook.Worksheets.Add()];
                summarySheet.Name = "Summary";

                // Write headers
                summarySheet.Cells["A1"].PutValue("Year");
                summarySheet.Cells["B1"].PutValue("Month");
                summarySheet.Cells["C1"].PutValue("Total Sales");

                // Apply a simple style to the header row
                Style headerStyle = workbook.CreateStyle();
                headerStyle.Font.IsBold = true;
                headerStyle.ForegroundColor = System.Drawing.Color.LightGray;
                headerStyle.Pattern = BackgroundType.Solid;
                StyleFlag flag = new StyleFlag();
                flag.All = true;
                summarySheet.Cells.CreateRange("A1:C1").ApplyStyle(headerStyle, flag);

                // Write grouped data
                int rowIndex = 1; // zero‑based index; row 1 is the second row (after header)
                foreach (var item in summary)
                {
                    summarySheet.Cells[rowIndex, 0].PutValue(item.Year);
                    summarySheet.Cells[rowIndex, 1].PutValue(item.Month);
                    summarySheet.Cells[rowIndex, 2].PutValue(item.TotalSales);
                    rowIndex++;
                }

                // Auto‑fit columns for better readability
                summarySheet.AutoFitColumns();

                // Save the workbook with the summary sheet
                workbook.Save(outputPath, SaveFormat.Xlsx);
                Console.WriteLine($"Sales trend summary successfully saved to '{outputPath}'.");
            }
            catch (Exception ex)
            {
                Console.WriteLine("An error occurred while processing the workbook:");
                Console.WriteLine(ex.Message);
            }
        }
    }
}