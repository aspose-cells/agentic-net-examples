// Title: Generate a progress‑bar style stacked column chart with completed and remaining series using Aspose.Cells for .NET (C#)
// Common Searches: how to create a stacked column chart that looks like a progress bar in Aspose.Cells C# | Aspose.Cells set gap width to zero for continuous bars in stacked column chart | assign custom colors to completed and remaining series in Aspose.Cells chart | configure value axis range 0 to 100 for percentage‑based progress chart using Aspose.Cells | add task names as category labels to a stacked column chart in Aspose.Cells .NET
// Tags: stacked column progress bar Aspose.Cells | chart gap width zero Aspose.Cells | series colors green gray Aspose.Cells | percentage axis 0-100 Aspose.Cells | category labels from cells Aspose.Cells

using System;
using System.Drawing;
using System.IO;
using Aspose.Cells;
using Aspose.Cells.Charts;

// The sample creates a workbook, writes task names with completed and remaining percentages, adds a stacked column chart that functions as a progress bar, sets custom green and light‑gray colors for the series, removes column gaps for a continuous look, configures the value axis from 0 to 100, assigns task names as X‑axis labels, and saves the file as ProgressBarChart.xlsx.
class Program
{
    static void Main()
    {
        try
        {
            // Create a new workbook and get the first worksheet
            Workbook workbook = new Workbook();
            Worksheet sheet = workbook.Worksheets[0];
            Cells cells = sheet.Cells;

            // Sample data for progress bar chart
            string[] tasks = { "Task A", "Task B", "Task C", "Task D" };
            double[] completed = { 30, 70, 45, 90 };
            double[] remaining = { 70, 30, 55, 10 };

            // Write headers
            cells["A1"].PutValue("Task");
            cells["B1"].PutValue("Completed");
            cells["C1"].PutValue("Remaining");

            // Populate data rows
            for (int i = 0; i < tasks.Length; i++)
            {
                cells[i + 1, 0].PutValue(tasks[i]);          // Column A
                cells[i + 1, 1].PutValue(completed[i]);      // Column B
                cells[i + 1, 2].PutValue(remaining[i]);      // Column C
            }

            // Add a stacked column chart (acts as a progress bar)
            int chartIndex = sheet.Charts.Add(ChartType.ColumnStacked, 5, 0, 20, 10);
            Chart chart = sheet.Charts[chartIndex];
            chart.Title.Text = "Progress Bar Chart";

            // Add series for Completed and Remaining work
            chart.NSeries.Add("B2:B5", true); // Completed
            chart.NSeries.Add("C2:C5", true); // Remaining

            // Assign series names
            chart.NSeries[0].Name = "Completed";
            chart.NSeries[1].Name = "Remaining";

            // Set category (X‑axis) labels to task names
            chart.NSeries.CategoryData = "A2:A5";

            // Format series colors
            chart.NSeries[0].Area.ForegroundColor = Color.Green;
            chart.NSeries[1].Area.ForegroundColor = Color.LightGray;

            // Remove gaps between columns to make the bars appear continuous
            chart.GapWidth = 0;

            // Configure the value axis to reflect percentages (0‑100)
            chart.ValueAxis.MinValue = 0;
            chart.ValueAxis.MaxValue = 100;
            chart.ValueAxis.MajorUnit = 20;

            // Keep legend for clarity
            chart.ShowLegend = true;

            // Save the workbook
            string outputPath = "ProgressBarChart.xlsx";
            string outputDir = Path.GetDirectoryName(Path.GetFullPath(outputPath));

            if (!string.IsNullOrEmpty(outputDir) && !Directory.Exists(outputDir))
            {
                Directory.CreateDirectory(outputDir);
            }

            workbook.Save(outputPath, SaveFormat.Xlsx);
            Console.WriteLine($"Workbook saved successfully to '{outputPath}'.");
        }
        catch (Exception ex)
        {
            Console.WriteLine($"An error occurred: {ex.Message}");
        }
    }
}
