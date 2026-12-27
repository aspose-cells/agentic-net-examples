using System;
using System.Drawing;
using Aspose.Cells;
using Aspose.Cells.Charts;
using Aspose.Cells.Drawing;

namespace AssignSeriesColors
{
    class Program
    {
        static void Main(string[] args)
        {
            try
            {
                // Create a new workbook and get the first worksheet
                Workbook workbook = new Workbook();
                Worksheet worksheet = workbook.Worksheets[0];

                // ------------------------------------------------------------
                // Populate sample data
                // ------------------------------------------------------------
                // Categories (X‑axis)
                worksheet.Cells["A1"].PutValue("Category");
                worksheet.Cells["A2"].PutValue("Q1");
                worksheet.Cells["A3"].PutValue("Q2");
                worksheet.Cells["A4"].PutValue("Q3");
                worksheet.Cells["A5"].PutValue("Q4");

                // Series 1 values
                worksheet.Cells["B1"].PutValue("Series 1");
                worksheet.Cells["B2"].PutValue(30);
                worksheet.Cells["B3"].PutValue(40);
                worksheet.Cells["B4"].PutValue(20);
                worksheet.Cells["B5"].PutValue(10);

                // Series 2 values
                worksheet.Cells["C1"].PutValue("Series 2");
                worksheet.Cells["C2"].PutValue(20);
                worksheet.Cells["C3"].PutValue(30);
                worksheet.Cells["C4"].PutValue(25);
                worksheet.Cells["C5"].PutValue(15);

                // Series 3 values
                worksheet.Cells["D1"].PutValue("Series 3");
                worksheet.Cells["D2"].PutValue(10);
                worksheet.Cells["D3"].PutValue(20);
                worksheet.Cells["D4"].PutValue(30);
                worksheet.Cells["D5"].PutValue(40);

                // ------------------------------------------------------------
                // Add a stacked bar chart
                // ------------------------------------------------------------
                // Note: In Aspose.Cells the stacked bar chart type is BarStacked
                int chartIndex = worksheet.Charts.Add(ChartType.BarStacked, 7, 0, 25, 10);
                Chart chart = worksheet.Charts[chartIndex];

                // Add three series – each column (B, C, D) becomes a series
                chart.NSeries.Add("B2:B5", true); // Series 1
                chart.NSeries.Add("C2:C5", true); // Series 2
                chart.NSeries.Add("D2:D5", true); // Series 3

                // Set the category (X‑axis) data
                chart.NSeries.CategoryData = "A2:A5";

                // ------------------------------------------------------------
                // Assign custom colors to each series
                // ------------------------------------------------------------
                Color[] seriesColors = new Color[]
                {
                    Color.FromArgb(0x4F, 0x81, 0xBD), // Blue shade
                    Color.FromArgb(0xC0, 0x50, 0x4D), // Red shade
                    Color.FromArgb(0x9B, 0xBA, 0x59)  // Green shade
                };

                for (int i = 0; i < chart.NSeries.Count; i++)
                {
                    Series series = chart.NSeries[i];

                    // Set solid fill type
                    series.Area.FillFormat.FillType = FillType.Solid;

                    // Apply the desired foreground color (solid fill)
                    series.Area.ForegroundColor = seriesColors[i];
                }

                // ------------------------------------------------------------
                // Save the workbook
                // ------------------------------------------------------------
                string outputPath = "StackedBarCustomColors.xlsx";
                workbook.Save(outputPath);
                Console.WriteLine($"Workbook saved successfully to '{outputPath}'.");
            }
            catch (Exception ex)
            {
                Console.WriteLine("An error occurred:");
                Console.WriteLine(ex.Message);
            }
        }
    }
}