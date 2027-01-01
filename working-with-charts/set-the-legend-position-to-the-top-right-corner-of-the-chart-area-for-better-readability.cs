// Title: How to position a chart legend in the top‑right corner of an Excel column chart using Aspose.Cells for .NET (C#)
// Common Searches: C# Aspose.Cells set chart legend to top right corner | Aspose.Cells place legend inside plot area corner .NET | disable legend overlay on Excel chart with Aspose.Cells C# | example of moving chart legend to corner using Aspose.Cells | Aspose.Cells column chart legend positioning code sample
// Tags: Aspose.Cells chart legend corner positioning | Aspose.Cells disable legend overlay | Aspose.Cells column chart legend top right | Aspose.Cells set Legend.Position property | Aspose.Cells Excel chart legend placement .NET

using System;
using Aspose.Cells;
using Aspose.Cells.Charts;

namespace LegendPositionDemo
{
    // The sample creates a workbook, adds sample data, inserts a column chart, sets the legend position to the top‑right corner inside the plot area, disables overlay so the legend does not cover the data, and saves the file as LegendTopRight.xlsx.
    class Program
    {
        static void Main(string[] args)
        {
            try
            {
                // Create a new workbook and get the first worksheet
                Workbook workbook = new Workbook();
                Worksheet sheet = workbook.Worksheets[0];

                // Populate sample data for the chart
                sheet.Cells["A1"].PutValue("Category");
                sheet.Cells["B1"].PutValue("Value");
                sheet.Cells["A2"].PutValue("A");
                sheet.Cells["A3"].PutValue("B");
                sheet.Cells["A4"].PutValue("C");
                sheet.Cells["B2"].PutValue(10);
                sheet.Cells["B3"].PutValue(20);
                sheet.Cells["B4"].PutValue(30);

                // Add a column chart to the worksheet
                int chartIndex = sheet.Charts.Add(ChartType.Column, 5, 0, 20, 8);
                Chart chart = sheet.Charts[chartIndex];

                // Set the data source for the chart
                chart.NSeries.Add("B2:B4", true);
                chart.NSeries.CategoryData = "A2:A4";

                // Position the legend in the top‑right corner of the chart area.
                // LegendPositionType.Corner places the legend inside the plot area, typically at the top‑right.
                chart.Legend.Position = LegendPositionType.Corner;

                // Ensure the legend does not overlay the plot area
                chart.Legend.IsOverLay = false;

                // Save the workbook
                string outputPath = "LegendTopRight.xlsx";
                workbook.Save(outputPath, SaveFormat.Xlsx);
                Console.WriteLine($"Workbook saved successfully to '{outputPath}'. Legend positioned at top‑right corner.");
            }
            catch (Exception ex)
            {
                Console.WriteLine("An error occurred:");
                Console.WriteLine(ex.Message);
            }
        }
    }
}
