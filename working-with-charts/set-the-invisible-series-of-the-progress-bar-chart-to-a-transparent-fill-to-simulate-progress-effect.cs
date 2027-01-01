// Title: Make the Remaining Series Transparent in a Stacked Column Progress Bar Chart Using Aspose.Cells for .NET
// Common Searches: asp.net set series transparency in stacked column chart Aspose.Cells | how to hide a series from the legend in an Aspose.Cells chart c# | create a progress bar chart with an invisible series using Aspose.Cells .NET | set transparent fill for a chart series Aspose.Cells example | remove chart area borders in Aspose.Cells stacked column chart
// Tags: transparent series fill Aspose.Cells | stacked column progress bar Aspose.Cells | hide series legend entry Aspose.Cells | chart area border removal Aspose.Cells | save workbook as xlsx Aspose.Cells

using System;
using System.IO;
using Aspose.Cells;
using Aspose.Cells.Charts;
using Aspose.Cells.Drawing;   // Required for FillPattern enum
using System.Drawing;

// The example creates a workbook, adds task data, builds a stacked column chart to simulate a progress bar, applies a solid fill to the visible 'Completed' series, makes the 'Remaining' series fully transparent, deletes its legend entry, removes chart borders, and saves the file as an XLSX workbook.
class Program
{
    static void Main()
    {
        try
        {
            // Create a new workbook and get the first worksheet
            Workbook workbook = new Workbook();
            Worksheet sheet = workbook.Worksheets[0];

            // -------------------------------------------------
            // Prepare data for a progress bar (stacked column)
            // -------------------------------------------------
            // Category (e.g., tasks)
            sheet.Cells["A1"].PutValue("Task");
            sheet.Cells["A2"].PutValue("Task 1");
            sheet.Cells["A3"].PutValue("Task 2");
            sheet.Cells["A4"].PutValue("Task 3");

            // Completed portion (progress)
            sheet.Cells["B1"].PutValue("Completed");
            sheet.Cells["B2"].PutValue(30);   // 30%
            sheet.Cells["B3"].PutValue(70);   // 70%
            sheet.Cells["B4"].PutValue(50);   // 50%

            // Remaining portion (invisible)
            sheet.Cells["C1"].PutValue("Remaining");
            sheet.Cells["C2"].PutValue(70);   // 100 - 30
            sheet.Cells["C3"].PutValue(30);   // 100 - 70
            sheet.Cells["C4"].PutValue(50);   // 100 - 50

            // -------------------------------------------------
            // Add a stacked column chart to simulate a progress bar
            // -------------------------------------------------
            // Note: In Aspose.Cells the stacked column chart type is ColumnStacked
            int chartIndex = sheet.Charts.Add(ChartType.ColumnStacked, 6, 0, 20, 15);
            Chart chart = sheet.Charts[chartIndex];

            // Add the "Completed" series (visible)
            int completedSeriesIndex = chart.NSeries.Add("B2:B4", true);
            Series completedSeries = chart.NSeries[completedSeriesIndex];
            completedSeries.Name = "Completed";

            // Set a solid fill color for the visible part
            completedSeries.Area.FillFormat.Pattern = FillPattern.Solid;
            // Optional: set a specific color if the API supports it
            // completedSeries.Area.FillFormat.ForeColor = Color.Green;

            // Add the "Remaining" series (invisible)
            int remainingSeriesIndex = chart.NSeries.Add("C2:C4", true);
            Series remainingSeries = chart.NSeries[remainingSeriesIndex];
            remainingSeries.Name = "Remaining";

            // Make the remaining series fully transparent
            remainingSeries.Area.FillFormat.Pattern = FillPattern.Solid;
            remainingSeries.Area.FillFormat.Transparency = 1.0; // 0 = opaque, 1 = fully transparent

            // Hide the invisible series from the legend (optional)
            remainingSeries.LegendEntry.IsDeleted = true;

            // Set category (X) axis labels
            chart.NSeries.CategoryData = "A2:A4";

            // Remove chart borders for a cleaner look (optional)
            chart.ChartArea.Border.IsVisible = false;
            chart.PlotArea.Border.IsVisible = false;

            // Save the workbook
            string outputPath = "ProgressBarChart.xlsx";
            workbook.Save(outputPath, SaveFormat.Xlsx);
            Console.WriteLine($"Workbook saved to {outputPath}");
        }
        catch (Exception ex)
        {
            Console.WriteLine($"Error: {ex.Message}");
        }
    }
}
