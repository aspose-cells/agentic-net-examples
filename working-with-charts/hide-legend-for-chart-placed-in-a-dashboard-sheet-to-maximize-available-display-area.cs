// Title: Hide the legend of a column chart on a dashboard worksheet using Aspose.Cells for .NET (C#)
// Common Searches: C# Aspose.Cells hide chart legend on dashboard worksheet | How to remove legend from a column chart using Aspose.Cells for .NET | Set chart.Legend.IsDeleted true to hide legend in Aspose.Cells C# | Maximize chart display area by hiding legend in an Excel dashboard with Aspose.Cells | Programmatically hide chart legend in an Aspose.Cells workbook
// Tags: Aspose.Cells chart legend removal C# | IsDeleted property for chart legend Aspose.Cells | dashboard sheet chart layout Aspose.Cells | column chart without legend Aspose.Cells | optimize chart area Aspose.Cells

using System;
using Aspose.Cells;
using Aspose.Cells.Charts;

namespace HideChartLegendDemo
{
    // The example creates a new workbook, adds a worksheet named "Dashboard", fills it with sample data, inserts a column chart, configures its series and categories, sets a title, hides the chart legend by setting chart.Legend.IsDeleted to true, and saves the file as an XLSX workbook.
    class Program
    {
        static void Main(string[] args)
        {
            // Path to the output workbook
            string outputPath = "DashboardWithHiddenLegend.xlsx";

            // Create a new workbook
            Workbook workbook = new Workbook();

            // Add a worksheet that will act as the dashboard
            Worksheet dashboard = workbook.Worksheets[0];
            dashboard.Name = "Dashboard";

            // -------------------------------------------------
            // Populate sample data that the chart will use
            // -------------------------------------------------
            dashboard.Cells["A1"].PutValue("Category");
            dashboard.Cells["B1"].PutValue("Value");
            dashboard.Cells["A2"].PutValue("Q1");
            dashboard.Cells["B2"].PutValue(120);
            dashboard.Cells["A3"].PutValue("Q2");
            dashboard.Cells["B3"].PutValue(150);
            dashboard.Cells["A4"].PutValue("Q3");
            dashboard.Cells["B4"].PutValue(180);
            dashboard.Cells["A5"].PutValue("Q4");
            dashboard.Cells["B5"].PutValue(200);

            // -------------------------------------------------
            // Add a chart to the dashboard sheet
            // -------------------------------------------------
            // Parameters: chart type, upper left row, upper left column, lower right row, lower right column
            int chartIndex = dashboard.Charts.Add(ChartType.Column, 7, 0, 25, 10);
            Chart chart = dashboard.Charts[chartIndex];

            // Set the data range for the chart
            chart.NSeries.Add("B2:B5", true);          // Values
            chart.NSeries.CategoryData = "A2:A5";      // Categories

            // Optional: give the chart a title
            chart.Title.Text = "Quarterly Sales";

            // -------------------------------------------------
            // Hide the legend to maximize the display area
            // -------------------------------------------------
            // The Legend object has an IsDeleted property. Setting it to true removes the legend from the chart.
            chart.Legend.IsDeleted = true;

            // -------------------------------------------------
            // Save the workbook
            // -------------------------------------------------
            try
            {
                workbook.Save(outputPath, SaveFormat.Xlsx);
                Console.WriteLine($"Workbook saved successfully to '{outputPath}'. Legend is hidden.");
            }
            catch (Exception ex)
            {
                Console.WriteLine("Error saving workbook: " + ex.Message);
            }
        }
    }
}
