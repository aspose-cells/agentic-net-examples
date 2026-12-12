// Title: Generate a tornado‑style bar chart from sales data and export it as a PNG image using Aspose.Cells for .NET
// Common Searches: c# create tornado chart using Aspose.Cells bar chart | aspnet export Aspose.Cells chart to PNG file | set individual bar colors in Aspose.Cells chart c# | render worksheet with chart to image Aspose.Cells | compare 2022 and 2023 sales with tornado chart Aspose.Cells
// Tags: tornado style bar chart Aspose.Cells | custom point colors Aspose.Cells chart | chart rendering to PNG Aspose.Cells | sales data comparison chart C# | SheetRender image export Aspose.Cells

using System;
using System.Drawing;
using Aspose.Cells;
using Aspose.Cells.Charts;
using Aspose.Cells.Rendering;

namespace TornadoChartExport
{
    // The example creates a new workbook, fills it with region and sales figures for 2022 and 2023, adds a bar chart configured to look like a tornado chart, applies distinct colors to each data point in both series, sets a title, and uses SheetRender to export the worksheet containing the chart as a PNG image.
    class Program
    {
        static void Main(string[] args)
        {
            try
            {
                // 1. Create a new workbook and get the first worksheet
                Workbook workbook = new Workbook();
                Worksheet sheet = workbook.Worksheets[0];

                // 2. Populate sales data
                sheet.Cells["A1"].PutValue("Region");
                sheet.Cells["B1"].PutValue("Sales 2022");
                sheet.Cells["C1"].PutValue("Sales 2023");

                string[] regions = { "North", "South", "East", "West", "Central" };
                double[] sales2022 = { 120000, 95000, 78000, 110000, 86000 };
                double[] sales2023 = { 130000, 102000, 85000, 115000, 90000 };

                for (int i = 0; i < regions.Length; i++)
                {
                    int row = i + 2; // Data starts at row 2
                    sheet.Cells[row, 0].PutValue(regions[i]);          // Column A
                    sheet.Cells[row, 1].PutValue(sales2022[i]);       // Column B
                    sheet.Cells[row, 2].PutValue(sales2023[i]);       // Column C
                }

                // 3. Add a Tornado‑style chart.
                // Aspose.Cells does not have a dedicated Tornado chart type; a Bar chart can be used to achieve the same effect.
                int chartIndex = sheet.Charts.Add(ChartType.Bar, 7, 0, 25, 10);
                Chart chart = sheet.Charts[chartIndex];

                // Set the data source for the chart.
                chart.NSeries.Add("B2:B6", true); // 2022 sales (will appear on the left)
                chart.NSeries[0].Name = "2022";

                chart.NSeries.Add("C2:C6", true); // 2023 sales (will appear on the right)
                chart.NSeries[1].Name = "2023";

                // Category (X) axis labels come from column A.
                chart.NSeries.CategoryData = "A2:A6";

                // 4. Apply custom colors to each point in both series
                Color[] leftColors = {
                    Color.FromArgb(255, 79, 129, 189),   // Blue
                    Color.FromArgb(255, 192, 80, 77),    // Red
                    Color.FromArgb(255, 155, 187, 89),   // Green
                    Color.FromArgb(255, 128, 100, 162), // Purple
                    Color.FromArgb(255, 75, 172, 198)   // Cyan
                };

                Color[] rightColors = {
                    Color.FromArgb(255, 247, 150, 70),   // Orange
                    Color.FromArgb(255, 146, 208, 80),   // Light Green
                    Color.FromArgb(255, 255, 192, 0),    // Gold
                    Color.FromArgb(255, 112, 173, 71),   // Olive
                    Color.FromArgb(255, 0, 112, 192)    // Dark Blue
                };

                // Apply colors to series 0 (2022)
                ChartPointCollection points2022 = chart.NSeries[0].Points;
                for (int i = 0; i < points2022.Count; i++)
                {
                    points2022[i].Area.ForegroundColor = leftColors[i % leftColors.Length];
                }

                // Apply colors to series 1 (2023)
                ChartPointCollection points2023 = chart.NSeries[1].Points;
                for (int i = 0; i < points2023.Count; i++)
                {
                    points2023[i].Area.ForegroundColor = rightColors[i % rightColors.Length];
                }

                // Optional: Adjust chart title and axes
                chart.Title.Text = "Sales Comparison (Tornado Chart)";
                chart.Title.Font.Size = 14;
                chart.Title.Font.IsBold = true;

                // 5. Render the worksheet (which now contains the chart) to a PNG image
                ImageOrPrintOptions imgOptions = new ImageOrPrintOptions
                {
                    ImageType = Aspose.Cells.Drawing.ImageType.Png,
                    OnePagePerSheet = true,
                    Transparent = false
                };

                SheetRender renderer = new SheetRender(sheet, imgOptions);
                string outputPath = "tornado_chart.png";

                // Render the first (and only) page to the file
                renderer.ToImage(0, outputPath);
                renderer.Dispose();

                Console.WriteLine($"Tornado chart successfully exported to '{outputPath}'.");
            }
            catch (Exception ex)
            {
                Console.Error.WriteLine("An error occurred while creating the tornado chart:");
                Console.Error.WriteLine(ex.Message);
                Console.Error.WriteLine(ex.StackTrace);
            }
        }
    }
}
