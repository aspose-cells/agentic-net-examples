// Title: Apply series‑based font colors to Excel chart legend entries with transparent background using Aspose.Cells for .NET (C#)
// Common Searches: Aspose.Cells C# change legend entry font color based on series index | How to make Excel chart legend background transparent with Aspose.Cells .NET | Set custom colors for legend text in a column chart using Aspose.Cells API | C# Aspose.Cells example for styling legend entries with transparent fill | Apply different font colors to each series legend in an Aspose.Cells chart
// Tags: legend entry font color Aspose.Cells | transparent legend background Aspose.Cells | series index based legend styling C# | column chart legend customization Aspose.Cells | Aspose.Cells chart legend entry API

using System;
using System.Drawing;
using Aspose.Cells;
using Aspose.Cells.Charts;

namespace CustomLegendColorDemo
{
    // The sample creates a workbook, adds sample data and a column chart, then iterates over each series to assign a distinct font color to its legend entry, keeps the text fill enabled, and sets the legend entry background to transparent. It also positions the legend to the right, adjusts font size and boldness, and saves the file as an XLSX workbook.
    class Program
    {
        static void Main(string[] args)
        {
            // Path to output file
            const string outputPath = "CustomLegendColor.xlsx";

            try
            {
                // Create a new workbook and get the first worksheet
                Workbook workbook = new Workbook();
                Worksheet sheet = workbook.Worksheets[0];

                // Populate sample data
                // Categories
                sheet.Cells["A1"].PutValue("Category");
                sheet.Cells["A2"].PutValue("Q1");
                sheet.Cells["A3"].PutValue("Q2");
                sheet.Cells["A4"].PutValue("Q3");
                sheet.Cells["A5"].PutValue("Q4");

                // Series 1
                sheet.Cells["B1"].PutValue("Series 1");
                sheet.Cells["B2"].PutValue(40);
                sheet.Cells["B3"].PutValue(55);
                sheet.Cells["B4"].PutValue(30);
                sheet.Cells["B5"].PutValue(70);

                // Series 2
                sheet.Cells["C1"].PutValue("Series 2");
                sheet.Cells["C2"].PutValue(60);
                sheet.Cells["C3"].PutValue(45);
                sheet.Cells["C4"].PutValue(80);
                sheet.Cells["C5"].PutValue(50);

                // Series 3
                sheet.Cells["D1"].PutValue("Series 3");
                sheet.Cells["D2"].PutValue(20);
                sheet.Cells["D3"].PutValue(35);
                sheet.Cells["D4"].PutValue(55);
                sheet.Cells["D5"].PutValue(40);

                // Add a column chart
                int chartIndex = sheet.Charts.Add(ChartType.Column, 7, 0, 25, 15);
                Chart chart = sheet.Charts[chartIndex];

                // Add each series to the chart
                // Series 1
                chart.NSeries.Add("B2:B5", true);
                // Series 2
                chart.NSeries.Add("C2:C5", true);
                // Series 3
                chart.NSeries.Add("D2:D5", true);

                // Set category (X) axis data
                chart.NSeries.CategoryData = "A2:A5";

                // Define a set of colors to apply to legend entries
                Color[] legendColors = new Color[]
                {
                    Color.DarkBlue,
                    Color.DarkGreen,
                    Color.DarkRed,
                    Color.Purple,
                    Color.Orange
                };

                // Apply custom font color and transparent fill to each legend entry
                for (int i = 0; i < chart.NSeries.Count; i++)
                {
                    LegendEntry entry = chart.NSeries[i].LegendEntry;

                    // Ensure the entry is not deleted
                    entry.IsDeleted = false;

                    // Set the font color based on series index (cycle if more series than colors)
                    entry.Font.Color = legendColors[i % legendColors.Length];

                    // Keep the text fill enabled (so the color is visible)
                    entry.IsTextNoFill = false;

                    // Set the background (fill) of the legend entry to transparent
                    entry.BackgroundMode = BackgroundMode.Transparent;
                }

                // Optional: customize the overall legend appearance
                chart.Legend.Position = LegendPositionType.Right;
                chart.Legend.Font.Size = 11;
                chart.Legend.Font.IsBold = true;

                // Save the workbook
                workbook.Save(outputPath, SaveFormat.Xlsx);
                Console.WriteLine($"Workbook saved successfully to '{outputPath}'.");
            }
            catch (Exception ex)
            {
                Console.WriteLine("An error occurred while creating the chart:");
                Console.WriteLine(ex.Message);
                Console.WriteLine(ex.StackTrace);
            }
        }
    }
}
