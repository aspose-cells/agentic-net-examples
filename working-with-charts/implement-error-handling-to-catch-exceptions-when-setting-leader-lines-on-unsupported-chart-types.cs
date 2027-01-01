// Title: How to add error handling for leader lines on unsupported chart types with Aspose.Cells in C#
// Common Searches: C# Aspose.Cells catch exception when setting HasLeaderLines on a chart | how to safely enable leader lines for chart series using Aspose.Cells | Aspose.Cells example for handling unsupported chart types with leader lines | try‑catch leader line property in Aspose.Cells chart C# code | detect chart types that support leader lines before applying them in Aspose.Cells
// Tags: Aspose.Cells chart series leader lines exception handling | C# try‑catch for chart leader lines Aspose.Cells | validate chart type before applying leader lines Aspose.Cells | leader line styling with Aspose.Cells C# | handling unsupported chart types Aspose.Cells

using System;
using Aspose.Cells;
using Aspose.Cells.Charts;
using Aspose.Cells.Drawing;
using System.Drawing;

// The sample creates a workbook, adds several different chart types, and attempts to enable leader lines on each chart's first series. Leader‑line settings are wrapped in a try‑catch block to capture exceptions thrown for chart types that do not support them, logging success or error messages, and finally saves the workbook as LeaderLinesDemo.xlsx.
class Program
{
    static void Main()
    {
        // Create a new workbook and get the first worksheet
        Workbook workbook = new Workbook();
        Worksheet worksheet = workbook.Worksheets[0];

        // Populate sample data for the charts
        worksheet.Cells["A1"].PutValue("Category");
        worksheet.Cells["B1"].PutValue("Value");
        worksheet.Cells["A2"].PutValue("A");
        worksheet.Cells["A3"].PutValue("B");
        worksheet.Cells["A4"].PutValue("C");
        worksheet.Cells["B2"].PutValue(10);
        worksheet.Cells["B3"].PutValue(20);
        worksheet.Cells["B4"].PutValue(30);

        // Chart types to test – some support leader lines, others do not
        ChartType[] chartTypes = new ChartType[]
        {
            ChartType.Pie,
            ChartType.Doughnut,
            ChartType.Column,
            ChartType.Line,
            ChartType.Scatter
        };

        int startRow = 5;

        foreach (ChartType chartType in chartTypes)
        {
            try
            {
                // Add the chart
                int chartIndex = worksheet.Charts.Add(chartType, startRow, 0, startRow + 12, 8);
                Chart chart = worksheet.Charts[chartIndex];

                // Set data source
                chart.NSeries.Add("B2:B4", true);
                chart.NSeries.CategoryData = "A2:A4";

                // Attempt to enable leader lines on the first series
                Series series = chart.NSeries[0];
                series.HasLeaderLines = true; // May throw for unsupported chart types

                // Customize leader line appearance
                series.LeaderLines.IsAuto = false;
                series.LeaderLines.Style = LineType.Dot;
                series.LeaderLines.WeightPt = 1.5;
                series.LeaderLines.Color = Color.Blue;

                Console.WriteLine($"Leader lines applied successfully to {chartType} chart.");
            }
            catch (Exception ex)
            {
                // Catch any exception that occurs when setting leader lines
                Console.WriteLine($"Error: Cannot set leader lines on {chartType} chart. {ex.Message}");
            }

            // Move down for the next chart
            startRow += 14;
        }

        // Save the workbook
        string outputPath = "LeaderLinesDemo.xlsx";
        workbook.Save(outputPath);
        Console.WriteLine($"Workbook saved to '{outputPath}'.");
    }
}
