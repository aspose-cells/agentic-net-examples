// Title: How to set a custom RGB solid fill color for chart series in Aspose.Cells for .NET
// Common Searches: Aspose.Cells C# set series fill color using RGB value | Apply corporate branding color to Excel chart series with Aspose.Cells .NET | Change column chart series area and marker color to solid RGB in Aspose.Cells | Use FillType.Solid to color chart series in a C# Aspose.Cells workbook | Set solid fill for chart series area and markers in Aspose.Cells
// Tags: Aspose.Cells chart series solid fill | C# set series area color Aspose.Cells | RGB fill color for Excel chart series | FillType.Solid Aspose.Cells example | custom marker color Aspose.Cells chart

using System;
using System.Drawing;
using System.IO;
using Aspose.Cells;
using Aspose.Cells.Charts;
using Aspose.Cells.Drawing; // Required for FillType enum

namespace SeriesFillColorDemo
{
    // The example creates a workbook, adds a column chart with two series, and applies a corporate RGB color (#1A2B3C) as a solid fill to each series' area and markers using FillType.Solid, then saves the file as an XLSX workbook.
    class Program
    {
        static void Main(string[] args)
        {
            try
            {
                // Create a new workbook (no external template required)
                Workbook workbook = new Workbook();

                // Access the first worksheet
                Worksheet worksheet = workbook.Worksheets[0];

                // Populate sample data for the chart
                worksheet.Cells["A1"].PutValue("Category");
                worksheet.Cells["A2"].PutValue("Q1");
                worksheet.Cells["A3"].PutValue("Q2");
                worksheet.Cells["A4"].PutValue("Q3");
                worksheet.Cells["A5"].PutValue("Q4");

                worksheet.Cells["B1"].PutValue("Sales 2023");
                worksheet.Cells["B2"].PutValue(120);
                worksheet.Cells["B3"].PutValue(150);
                worksheet.Cells["B4"].PutValue(180);
                worksheet.Cells["B5"].PutValue(200);

                worksheet.Cells["C1"].PutValue("Sales 2024");
                worksheet.Cells["C2"].PutValue(130);
                worksheet.Cells["C3"].PutValue(160);
                worksheet.Cells["C4"].PutValue(190);
                worksheet.Cells["C5"].PutValue(210);

                // Add a column chart
                int chartIndex = worksheet.Charts.Add(ChartType.Column, 7, 0, 25, 15);
                Chart chart = worksheet.Charts[chartIndex];

                // First series (2023)
                chart.NSeries.Add("B2:B5", true);
                chart.NSeries[0].Name = "='Sheet1'!$B$1";

                // Second series (2024)
                chart.NSeries.Add("C2:C5", true);
                chart.NSeries[1].Name = "='Sheet1'!$C$1";

                // Category (X) axis data
                chart.NSeries.CategoryData = "A2:A5";

                // Corporate branding color (example: #1A2B3C)
                Color corporateColor = Color.FromArgb(0x1A, 0x2B, 0x3C);

                // Apply the corporate fill color to each series
                foreach (Series series in chart.NSeries)
                {
                    try
                    {
                        // Solid fill for the series area
                        series.Area.FillFormat.FillType = FillType.Solid;
                        series.Area.FillFormat.SolidFill.Color = corporateColor;

                        // Consistent marker appearance
                        series.Marker.MarkerStyle = ChartMarkerType.Circle;
                        series.Marker.MarkerSize = 8;
                        series.Marker.Border.Color = corporateColor;
                        series.Marker.BackgroundColor = corporateColor;
                    }
                    catch (Exception ex)
                    {
                        Console.WriteLine($"Error applying fill to series: {ex.Message}");
                    }
                }

                // Save the workbook
                string outputPath = "SeriesFillColorDemo.xlsx";
                workbook.Save(outputPath, SaveFormat.Xlsx);
                Console.WriteLine($"Workbook saved successfully to '{outputPath}'.");
            }
            catch (Exception ex)
            {
                Console.WriteLine("An error occurred while creating the chart with series fill color:");
                Console.WriteLine(ex.Message);
                Console.WriteLine(ex.StackTrace);
            }
        }
    }
}
