using System;
using Aspose.Cells;
using Aspose.Cells.Charts;

namespace RefreshChartDemo
{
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

                // -------------------------------------------------
                // Step 1: Populate source data for the chart
                // -------------------------------------------------
                // Header
                cells["A1"].PutValue("Month");
                cells["B1"].PutValue("Sales");

                // Sample data
                string[] months = { "Jan", "Feb", "Mar", "Apr" };
                double[] sales = { 1200, 1500, 1800, 2100 };

                for (int i = 0; i < months.Length; i++)
                {
                    cells[i + 2, 0].PutValue(months[i]);   // Column A
                    cells[i + 2, 1].PutValue(sales[i]);   // Column B
                }

                // -------------------------------------------------
                // Step 2: Add a column chart linked to the data
                // -------------------------------------------------
                int chartIndex = sheet.Charts.Add(ChartType.Column, 6, 0, 20, 8);
                Chart chart = sheet.Charts[chartIndex];

                // Set the data range for the series (values) and categories (months)
                chart.NSeries.Add("B2:B5", true);
                chart.NSeries.CategoryData = "A2:A5";

                // Give the series a name
                chart.NSeries[0].Name = "Quarterly Sales";

                // Save the workbook with the initial chart
                string initialFile = "ChartBeforeRefresh.xlsx";
                workbook.Save(initialFile, SaveFormat.Xlsx);
                Console.WriteLine($"Workbook saved: {initialFile}");

                // -------------------------------------------------
                // Step 3: Update the source cells (simulate new data)
                // -------------------------------------------------
                double[] newSales = { 1300, 1600, 1900, 2200 };
                for (int i = 0; i < newSales.Length; i++)
                {
                    cells[i + 2, 1].PutValue(newSales[i]); // Update column B
                }

                // -------------------------------------------------
                // Step 4: Refresh the chart so it reflects the new values
                // -------------------------------------------------
                // Aspose.Cells does not automatically redraw charts after cell changes.
                // Calling CalculateFormula forces a refresh of chart data.
                workbook.CalculateFormula();
                Console.WriteLine("Chart data refreshed using Workbook.CalculateFormula().");

                // -------------------------------------------------
                // Step 5: Save the workbook after refresh
                // -------------------------------------------------
                string refreshedFile = "ChartAfterRefresh.xlsx";
                workbook.Save(refreshedFile, SaveFormat.Xlsx);
                Console.WriteLine($"Workbook saved after refresh: {refreshedFile}");
            }
            catch (Exception ex)
            {
                Console.WriteLine($"An error occurred: {ex.Message}");
            }
        }
    }
}