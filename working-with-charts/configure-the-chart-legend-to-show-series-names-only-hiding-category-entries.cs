using System;
using Aspose.Cells;
using Aspose.Cells.Charts;

namespace ChartLegendSeriesOnly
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

                // Populate sample data for the chart
                // Categories (X‑axis)
                sheet.Cells["A2"].PutValue("Q1");
                sheet.Cells["A3"].PutValue("Q2");
                sheet.Cells["A4"].PutValue("Q3");
                sheet.Cells["A5"].PutValue("Q4");

                // Series 1
                sheet.Cells["B1"].PutValue("Product A");
                sheet.Cells["B2"].PutValue(120);
                sheet.Cells["B3"].PutValue(150);
                sheet.Cells["B4"].PutValue(130);
                sheet.Cells["B5"].PutValue(170);

                // Series 2
                sheet.Cells["C1"].PutValue("Product B");
                sheet.Cells["C2"].PutValue(80);
                sheet.Cells["C3"].PutValue(95);
                sheet.Cells["C4"].PutValue(100);
                sheet.Cells["C5"].PutValue(110);

                // Add a column chart
                int chartIndex = sheet.Charts.Add(ChartType.Column, 7, 0, 25, 15);
                Chart chart = sheet.Charts[chartIndex];

                // Add the series
                chart.NSeries.Add("B2:B5", true); // Product A
                chart.NSeries.Add("C2:C5", true); // Product B

                // Set category (X‑axis) data
                chart.NSeries.CategoryData = "A2:A5";

                // Configure the legend (default shows only series names)
                Legend legend = chart.Legend;
                // Optional: set legend position if the enum is available in the used version
                // legend.Position = LegendPosition.Bottom;
                // legend.IsOverlay = false;

                // Save the workbook
                string outputPath = "ChartLegendSeriesOnly.xlsx";
                workbook.Save(outputPath);
                Console.WriteLine($"Workbook saved successfully to '{outputPath}'.");
            }
            catch (Exception ex)
            {
                Console.WriteLine("An error occurred: " + ex.Message);
            }
        }
    }
}