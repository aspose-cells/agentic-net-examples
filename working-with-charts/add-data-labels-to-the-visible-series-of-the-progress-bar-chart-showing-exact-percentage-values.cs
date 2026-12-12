// Title: Add inside‑end percentage data labels to the visible series of a stacked bar progress chart using Aspose.Cells for .NET
// Common Searches: Aspose.Cells C# add percentage labels to stacked bar chart series | show only completed series data labels in a progress bar chart with Aspose.Cells | format data labels as whole number percentages inside bars in .NET Excel chart | hide background series in Aspose.Cells stacked bar chart | set label position to InsideEnd for Aspose.Cells chart series
// Tags: add percentage data labels Aspose.Cells | inside end label position Aspose.Cells chart | hide background series stacked bar Aspose.Cells | format data labels whole number percentage C# | progress bar stacked chart Aspose.Cells .NET | configure data labels visible series Aspose.Cells | stacked bar chart percentage labels Excel .NET

using System;
using System.IO;
using Aspose.Cells;
using Aspose.Cells.Charts;
using Aspose.Cells.Drawing;
using System.Drawing;

// Creates an Excel workbook with a stacked bar chart that represents task progress, hides the background series, and applies inside‑end whole‑number percentage data labels only to the visible 'Completed' series using Aspose.Cells for .NET.
class Program
{
    static void Main()
    {
        try
        {
            // Path to the output file
            const string outputPath = "ProgressBarChartWithPercentLabels.xlsx";

            // Ensure the output directory exists
            string outputDir = Path.GetDirectoryName(outputPath);
            if (!string.IsNullOrEmpty(outputDir) && !Directory.Exists(outputDir))
            {
                Directory.CreateDirectory(outputDir);
            }

            // Create a new workbook
            Workbook workbook = new Workbook();

            // Access the first worksheet
            Worksheet sheet = workbook.Worksheets[0];

            // ------------------------------------------------------------
            // Sample data for a progress bar (stacked bar) chart
            // ------------------------------------------------------------
            // Column A – Task names
            // Column B – Completed portion (value)
            // Column C – Remaining portion (value) – will be hidden
            sheet.Cells["A1"].PutValue("Task");
            sheet.Cells["B1"].PutValue("Completed");
            sheet.Cells["C1"].PutValue("Remaining");

            sheet.Cells["A2"].PutValue("Design");
            sheet.Cells["B2"].PutValue(70);
            sheet.Cells["C2"].PutValue(30);

            sheet.Cells["A3"].PutValue("Development");
            sheet.Cells["B3"].PutValue(45);
            sheet.Cells["C3"].PutValue(55);

            sheet.Cells["A4"].PutValue("Testing");
            sheet.Cells["B4"].PutValue(20);
            sheet.Cells["C4"].PutValue(80);

            // ------------------------------------------------------------
            // Add a stacked bar chart (used as a progress bar)
            // ------------------------------------------------------------
            int chartIndex = sheet.Charts.Add(ChartType.BarStacked, 6, 0, 20, 10);
            Chart chart = sheet.Charts[chartIndex];

            // Set the category (X) axis labels
            chart.NSeries.CategoryData = "A2:A4";

            // Add the "Completed" series (visible)
            chart.NSeries.Add("B2:B4", true);

            // Add the "Remaining" series (will be hidden to act as background)
            chart.NSeries.Add("C2:C4", true);

            // Hide the second series by setting its fill type to None
            Series remainingSeries = chart.NSeries[1];
            remainingSeries.Area.FillFormat.FillType = FillType.None;

            // ------------------------------------------------------------
            // Configure data labels for the visible series only
            // ------------------------------------------------------------
            for (int i = 0; i < chart.NSeries.Count; i++)
            {
                Series series = chart.NSeries[i];
                // Skip the hidden background series
                if (series == remainingSeries) continue;

                DataLabels labels = series.DataLabels;

                // Show percentage values only
                labels.ShowPercentage = true;
                labels.ShowValue = false;
                labels.ShowCategoryName = false;
                labels.ShowSeriesName = false;

                // Position the label inside the bar
                labels.Position = LabelPositionType.InsideEnd;

                // Display percentage as a whole number (e.g., 70%)
                labels.NumberFormat = "0%";

                // Optional styling for better contrast
                labels.Font.IsBold = true;
                labels.Font.Color = Color.White;
            }

            // Optional: format the chart appearance
            chart.Title.Text = "Project Progress";
            chart.Legend.Position = LegendPositionType.Bottom;

            // Save the workbook
            workbook.Save(outputPath, SaveFormat.Xlsx);

            Console.WriteLine($"Workbook saved to '{outputPath}'. Data labels with exact percentages are applied to the visible series.");
        }
        catch (Exception ex)
        {
            Console.WriteLine($"Error: {ex.Message}");
        }
    }
}
