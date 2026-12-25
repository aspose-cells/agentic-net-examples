using System;
using Aspose.Cells;
using Aspose.Cells.Charts;

namespace SalesLineChartDemo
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

                // Populate header row
                cells["A1"].PutValue("Quarter");
                cells["B1"].PutValue("Product A");
                cells["C1"].PutValue("Product B");
                cells["D1"].PutValue("Product C");

                // Populate sales data for four quarters
                string[] quarters = { "Q1", "Q2", "Q3", "Q4" };
                double[,] sales = {
                    { 12000, 15000, 13000 }, // Q1
                    { 14000, 16000, 15000 }, // Q2
                    { 13000, 17000, 16000 }, // Q3
                    { 15000, 18000, 17000 }  // Q4
                };

                for (int i = 0; i < quarters.Length; i++)
                {
                    int row = i + 2; // Data starts at row 2 (A2)
                    cells[row, 0].PutValue(quarters[i]);               // Column A: Quarter
                    cells[row, 1].PutValue(sales[i, 0]);               // Column B: Product A
                    cells[row, 2].PutValue(sales[i, 1]);               // Column C: Product B
                    cells[row, 3].PutValue(sales[i, 2]);               // Column D: Product C
                }

                // Add a line chart to the worksheet
                // Parameters: chart type, upper left row, upper left column, lower right row, lower right column
                int chartIndex = sheet.Charts.Add(ChartType.Line, 7, 0, 25, 8);
                Chart chart = sheet.Charts[chartIndex];

                // Set the data source for the chart (sales values for all products)
                chart.NSeries.Add("=Sheet1!$B$2:$D$5", true);

                // NOTE: In newer Aspose.Cells versions the Series class may not expose CategoryData.
                // The chart will use default categories (row numbers) if CategoryData is not set.
                // If needed, you can set categories via chart.NSeries[0].CategoryData in versions that support it.

                // Set chart title and legend
                chart.Title.Text = "Quarterly Sales Comparison";
                chart.ShowLegend = true;
                chart.Legend.Position = LegendPositionType.Bottom;

                // Optional: set a built‑in style for better visual appearance
                chart.Style = 2; // Built‑in style index

                // Save the workbook to a file
                string outputPath = "SalesLineChart.xlsx";
                workbook.Save(outputPath, SaveFormat.Xlsx);

                Console.WriteLine($"Line chart created and saved to '{outputPath}'.");
            }
            catch (Exception ex)
            {
                Console.WriteLine("An error occurred while creating the line chart:");
                Console.WriteLine(ex.Message);
            }
        }
    }
}