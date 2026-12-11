// Title: How to update a combo chart’s data source after expanding a ListObject table with Aspose.Cells for .NET
// Common Searches: Aspose.Cells C# update combo chart series after adding rows to a ListObject | Resize Excel table and refresh chart data source using Aspose.Cells .NET | Change combo chart values to use structured references after table expansion in C# | Programmatically adjust column‑line chart range when a table grows with Aspose.Cells | C# example for updating chart NSeries after resizing a ListObject
// Tags: Aspose.Cells resize ListObject table | Aspose.Cells update combo chart series | C# structured reference chart range | Aspose.Cells column line combo chart | Excel table expansion chart synchronization .NET

using System;
using Aspose.Cells;
using Aspose.Cells.Charts;
using Aspose.Cells.Tables;

namespace UpdateComboChartDataSource
{
    // The sample creates a workbook, fills a range with month, sales, and profit data, converts it into a ListObject named "SalesData", and adds a column‑line combo chart that references the table. After inserting additional rows, the ListObject is resized to include the new data, and the chart’s series Values and CategoryData are reassigned using structured references so the expanded table is reflected in the chart before saving the workbook.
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
                Cells cells = sheet.Cells;

                // -----------------------------------------------------------------
                // 2. Populate initial data for the table.
                //    Columns: Month, Sales, Profit
                // -----------------------------------------------------------------
                string[] months = { "Jan", "Feb", "Mar", "Apr", "May" };
                double[] sales = { 12000, 15000, 13000, 17000, 16000 };
                double[] profit = { 3000, 4000, 3500, 4500, 4200 };

                // Header row
                cells["A1"].PutValue("Month");
                cells["B1"].PutValue("Sales");
                cells["C1"].PutValue("Profit");

                // Data rows
                for (int i = 0; i < months.Length; i++)
                {
                    cells[i + 1, 0].PutValue(months[i]);   // Column A
                    cells[i + 1, 1].PutValue(sales[i]);   // Column B
                    cells[i + 1, 2].PutValue(profit[i]);  // Column C
                }

                // -----------------------------------------------------------------
                // 3. Convert the range into a ListObject (Excel Table).
                // -----------------------------------------------------------------
                // Table will cover A1:C6 (including header)
                ListObjectCollection tables = sheet.ListObjects;
                int tableIndex = tables.Add(0, 0, months.Length, 2, true);
                ListObject table = tables[tableIndex];
                table.DisplayName = "SalesData";
                // Apply a built‑in style for visual clarity (optional)
                table.TableStyleName = "TableStyleMedium9";

                // -----------------------------------------------------------------
                // 4. Add a Combo chart (Column + Line) that uses the table as source.
                // -----------------------------------------------------------------
                // Place the chart somewhere below the table.
                int chartIndex = sheet.Charts.Add(ChartType.Column, 8, 0, 25, 10);
                Chart chart = sheet.Charts[chartIndex];
                chart.Title.Text = "Monthly Sales & Profit";

                // Add the first series (Sales) – column series.
                chart.NSeries.Add("=SalesData[Sales]", true);
                chart.NSeries.CategoryData = "=SalesData[Month]";

                Series salesSeries = chart.NSeries[0];
                salesSeries.Type = ChartType.Column; // Explicit, though default.

                // Add the second series (Profit) – line series.
                chart.NSeries.Add("=SalesData[Profit]", true);
                Series profitSeries = chart.NSeries[1];
                profitSeries.Type = ChartType.Line;
                // Note: Setting a secondary axis is optional and may not be supported in older versions.

                // -----------------------------------------------------------------
                // 5. Modify the underlying table: add more rows of data.
                // -----------------------------------------------------------------
                string[] newMonths = { "Jun", "Jul", "Aug" };
                double[] newSales = { 18000, 19000, 17500 };
                double[] newProfit = { 4600, 4800, 4400 };

                // Determine the first empty row after the current table.
                int startRow = table.EndRow + 1;
                for (int i = 0; i < newMonths.Length; i++)
                {
                    cells[startRow + i, 0].PutValue(newMonths[i]);   // Month
                    cells[startRow + i, 1].PutValue(newSales[i]);   // Sales
                    cells[startRow + i, 2].PutValue(newProfit[i]);  // Profit
                }

                // Resize the table to include the newly added rows.
                table.Resize(table.StartRow, table.StartColumn,
                             table.EndRow + newMonths.Length, table.EndColumn, true);

                // -----------------------------------------------------------------
                // 6. Update the chart series data sources to reflect the expanded table.
                // -----------------------------------------------------------------
                // Structured references automatically adjust, but we set them explicitly.
                salesSeries.Values = "=SalesData[Sales]";
                profitSeries.Values = "=SalesData[Profit]";
                chart.NSeries.CategoryData = "=SalesData[Month]";

                // -----------------------------------------------------------------
                // 7. Save the workbook.
                // -----------------------------------------------------------------
                string outFile = "UpdatedComboChart.xlsx";
                workbook.Save(outFile, SaveFormat.Xlsx);
                Console.WriteLine($"Workbook saved successfully to '{outFile}'.");
            }
            catch (Exception ex)
            {
                Console.WriteLine("An error occurred:");
                Console.WriteLine(ex.Message);
                Console.WriteLine(ex.StackTrace);
            }
        }
    }
}
