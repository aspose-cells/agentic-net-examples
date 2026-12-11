// Title: Increase chart GapWidth to separate overlapping Gantt bars in a stacked bar chart with Aspose.Cells for .NET
// Common Searches: how to increase spacing between bars in a stacked bar chart using Aspose.Cells C# | Aspose.Cells C# set GapWidth for Gantt chart bars | make start series transparent for Gantt chart with Aspose.Cells .NET | adjust bar overlap in an Excel Gantt chart using Aspose.Cells | increase gap width to separate overlapping tasks in an Aspose.Cells chart
// Tags: Aspose.Cells chart gap width | Aspose.Cells stacked bar chart spacing | Aspose.Cells transparent start series | Aspose.Cells Gantt bar separation | Aspose.Cells bar overlap adjustment

using System;
using System.IO;
using Aspose.Cells;
using Aspose.Cells.Charts;
using Aspose.Cells.Drawing;
using System.Drawing;

// The example creates a workbook, fills it with task data, adds a stacked bar chart that serves as a Gantt chart, hides the start‑value series by making it transparent, sets the chart's GapWidth to 200 to widen the space between bars, notes that the Overlap property is unavailable, and saves the file as GanttChartAdjusted.xlsx.
class Program
{
    static void Main()
    {
        try
        {
            // Create a new workbook and get the first worksheet
            Workbook workbook = new Workbook();
            Worksheet worksheet = workbook.Worksheets[0];
            Cells cells = worksheet.Cells;

            // Sample data for a simple Gantt chart
            // Columns: Task Name | Start (in days) | Duration (in days)
            string[,] sampleData = new string[,]
            {
                { "Task", "Start", "Duration" },
                { "Task A", "1", "3" },
                { "Task B", "2", "4" },
                { "Task C", "3", "2" },
                { "Task D", "5", "3" }
            };

            // Populate the worksheet with the sample data
            for (int row = 0; row < sampleData.GetLength(0); row++)
            {
                for (int col = 0; col < sampleData.GetLength(1); col++)
                {
                    cells[row, col].PutValue(sampleData[row, col]);
                }
            }

            // Add a stacked bar chart which will act as a Gantt chart
            // Parameters: chart type, upper-left row, upper-left column, lower-right row, lower-right column
            int chartIndex = worksheet.Charts.Add(ChartType.BarStacked, 5, 0, 25, 10);
            Chart chart = worksheet.Charts[chartIndex];

            // First series: Start values – used only to offset the bars.
            // This series will be made invisible by setting its fill to transparent.
            chart.NSeries.Add("B2:B5", true);
            chart.NSeries[0].Area.FillFormat.FillType = FillType.Solid;
            chart.NSeries[0].Area.FillFormat.SolidFill.Color = Color.Transparent;
            chart.NSeries[0].Border.IsVisible = false;

            // Second series: Duration values – the visible Gantt bars.
            chart.NSeries.Add("C2:C5", false);

            // Set the category (vertical) axis labels to the task names.
            chart.NSeries.CategoryData = "A2:A5";

            // Adjust gap width to increase spacing between bars.
            chart.GapWidth = 200; // Larger values increase spacing.

            // Note: The Overlap property is not available in the current Aspose.Cells version.
            // If needed, adjust bar positioning via other chart settings.

            // Save the workbook to a file.
            string outputPath = "GanttChartAdjusted.xlsx";

            // Ensure the directory exists before saving (handle cases where only a file name is provided).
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
            Console.WriteLine($"Error: {ex.Message}");
        }
    }
}
