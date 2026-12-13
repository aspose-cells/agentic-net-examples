// Title: Configure the Z‑axis interval to show every other depth level in a 3‑D column chart with Aspose.Cells for .NET
// Common Searches: Aspose.Cells C# set Z axis tick label spacing for 3D column chart | Show every second depth label on a 3D chart using Aspose.Cells .NET | How to configure series axis interval in an Aspose.Cells 3D column chart C#
// Tags: Aspose.Cells series axis tick label spacing | 3D column chart Z axis interval C# | Aspose.Cells depth axis visibility setting | Aspose.Cells chart interval configuration

using System;
using Aspose.Cells;
using Aspose.Cells.Charts;

namespace AsposeCells3DDepthAxisExample
{
    // The example creates a workbook, populates category and depth data, adds a 3‑D column chart, and configures the chart's SeriesAxis (Z‑axis) to display every second depth label by disabling automatic tick label spacing and setting TickLabelSpacing to 2, then recalculates and saves the file as an XLSX workbook.
    class Program
    {
        static void Main(string[] args)
        {
            try
            {
                // Create a new workbook and get the first worksheet
                Workbook workbook = new Workbook();
                Worksheet sheet = workbook.Worksheets[0];

                // Populate sample data
                // Row 0 (A1, B1, C1, ...) – depth categories (Series)
                // Column A (A2, A3, ...) – category axis (X axis)
                // Values start from B2
                sheet.Cells["A1"].PutValue("Category");
                sheet.Cells["A2"].PutValue("Item 1");
                sheet.Cells["A3"].PutValue("Item 2");
                sheet.Cells["A4"].PutValue("Item 3");
                sheet.Cells["A5"].PutValue("Item 4");

                // Depth categories (Series names)
                sheet.Cells["B1"].PutValue("Depth 1");
                sheet.Cells["C1"].PutValue("Depth 2");
                sheet.Cells["D1"].PutValue("Depth 3");
                sheet.Cells["E1"].PutValue("Depth 4");
                sheet.Cells["F1"].PutValue("Depth 5");
                sheet.Cells["G1"].PutValue("Depth 6");

                // Fill numeric data for each depth/category combination
                Random rnd = new Random();
                for (int row = 2; row <= 5; row++) // rows 2..5 (Item 1..4)
                {
                    for (int col = 2; col <= 7; col++) // cols B..G (Depth 1..6)
                    {
                        sheet.Cells[row, col].PutValue(rnd.Next(10, 100));
                    }
                }

                // Add a 3‑D column chart
                int chartIndex = sheet.Charts.Add(ChartType.Column3D, 7, 0, 27, 15);
                Chart chart = sheet.Charts[chartIndex];

                // Set the data source for the chart
                // Category (X) axis data: A2:A5
                // Series (Depth) data: B1:G1 (names) and B2:G5 (values)
                chart.NSeries.Add("B2:G5", true);
                chart.NSeries.CategoryData = "A2:A5";

                // Configure the depth (Z) axis to show every second depth level
                // In Aspose.Cells the Z‑axis of a 3‑D chart is accessed via SeriesAxis
                Axis depthAxis = chart.SeriesAxis;
                depthAxis.IsAutoTickLabelSpacing = false; // disable automatic spacing
                depthAxis.TickLabelSpacing = 2;           // show every 2nd depth label
                depthAxis.IsVisible = true;               // make the depth axis visible

                // Recalculate the chart to apply changes
                chart.Calculate();

                // Save the workbook
                string outFile = "3DDepthAxisInterval.xlsx";
                workbook.Save(outFile, SaveFormat.Xlsx);
                Console.WriteLine($"Workbook saved to {outFile}");
            }
            catch (Exception ex)
            {
                Console.WriteLine($"Error: {ex.Message}");
            }
        }
    }
}
