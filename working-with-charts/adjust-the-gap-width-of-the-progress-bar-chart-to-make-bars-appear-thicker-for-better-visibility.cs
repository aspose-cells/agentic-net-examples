// Title: Set GapWidth to zero to create thicker bars in a progress‑bar column chart with Aspose.Cells for .NET
// Common Searches: Aspose.Cells C# set column chart gap width to zero | increase bar thickness in Excel progress bar chart using Aspose.Cells | remove gaps between columns in a chart with Aspose.Cells .NET | how to make Excel column chart bars appear thicker programmatically | adjust chart spacing for better visibility in Aspose.Cells C# example
// Tags: Aspose.Cells GapWidth property column chart | thick column bars Excel Aspose.Cells | progress bar chart styling Aspose.Cells | adjust column chart spacing .NET | Excel Xlsx chart formatting Aspose.Cells

using System;
using System.IO;
using Aspose.Cells;
using Aspose.Cells.Charts;

// The example loads or creates an Excel workbook, adds a column chart that acts as a progress bar, sets the chart's GapWidth to 0 to eliminate gaps and make the bars thicker, and saves the workbook as an Xlsx file using Aspose.Cells for .NET.
class Program
{
    static void Main()
    {
        // Paths for input and output workbooks
        string inputPath = "ProgressBarChart.xlsx";
        string outputPath = "ProgressBarChart_ThickBars.xlsx";

        Workbook workbook = null;

        try
        {
            if (File.Exists(inputPath))
            {
                // Load existing workbook
                workbook = new Workbook(inputPath);
            }
            else
            {
                // Create a new workbook with sample data and a column chart
                workbook = new Workbook();
                Worksheet sheet = workbook.Worksheets[0];
                Cells cells = sheet.Cells;

                // Sample data
                cells["A1"].PutValue("Task");
                cells["B1"].PutValue("Completion");
                cells["A2"].PutValue("Design");
                cells["B2"].PutValue(30);
                cells["A3"].PutValue("Development");
                cells["B3"].PutValue(55);
                cells["A4"].PutValue("Testing");
                cells["B4"].PutValue(80);
                cells["A5"].PutValue("Deployment");
                cells["B5"].PutValue(100);

                // Add a column chart (acts as a progress bar)
                int chartIndex = sheet.Charts.Add(ChartType.Column, 7, 0, 25, 10);
                Chart chart = sheet.Charts[chartIndex];
                chart.Title.Text = "Project Progress";

                // Set data source
                chart.NSeries.Add("B2:B5", true);
                chart.NSeries.CategoryData = "A2:A5";

                // Make bars touch each other (no gap)
                chart.GapWidth = 0;
                // Overlap property is not available in some versions; omitted.
            }
        }
        catch (Exception ex)
        {
            Console.WriteLine($"Error loading or creating workbook: {ex.Message}");
            return;
        }

        // Ensure there is at least one chart
        Worksheet ws = workbook.Worksheets[0];
        if (ws.Charts.Count == 0)
        {
            Console.WriteLine("No chart found in the workbook. Exiting.");
            return;
        }

        // Adjust gap width of the first chart to make bars thicker
        Chart progressChart = ws.Charts[0];
        progressChart.GapWidth = 0; // 0 = no gap (thickest bars)

        // Save the modified workbook
        try
        {
            workbook.Save(outputPath, SaveFormat.Xlsx);
            Console.WriteLine($"Workbook saved successfully to '{outputPath}'.");
        }
        catch (Exception ex)
        {
            Console.WriteLine($"Error saving workbook: {ex.Message}");
        }
    }
}
