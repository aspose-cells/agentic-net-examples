// Title: Clone an Excel chart, change its data source, and add the cloned chart to another worksheet with Aspose.Cells for .NET (C#)
// Common Searches: aspnet clone chart and set new series range using Aspose.Cells C# | duplicate an Excel chart to a different worksheet programmatically with Aspose.Cells | change chart data source after copying chart in Aspose.Cells .NET | preserve chart formatting when cloning chart in C# Aspose.Cells | add cloned chart to another sheet in workbook using Aspose.Cells API
// Tags: clone chart Aspose.Cells C# | update chart series range Aspose.Cells | insert chart into another worksheet Aspose.Cells | preserve chart visual properties Aspose.Cells | chart data source modification Aspose.Cells

using System;
using Aspose.Cells;
using Aspose.Cells.Charts;
using Aspose.Cells.Drawing;

namespace ChartCloneDemo
{
    // The example creates a workbook with two worksheets, populates the first sheet with sample data, adds a column chart referencing rows 2‑4, clones the chart onto the second worksheet, copies its visual settings, reassigns the series and category ranges to rows 7‑9, and saves the workbook as an XLSX file.
    class Program
    {
        static void Main(string[] args)
        {
            // Path where the resulting workbook will be saved
            string outputPath = "ClonedChartDemo.xlsx";

            // Create a new workbook with two worksheets
            Workbook workbook = new Workbook();
            Worksheet sourceSheet = workbook.Worksheets[0];
            sourceSheet.Name = "SourceData";

            Worksheet targetSheet = workbook.Worksheets.Add("ClonedChart");
            
            // -------------------------------------------------
            // 1. Populate source worksheet with sample data
            // -------------------------------------------------
            // Header
            sourceSheet.Cells["A1"].PutValue("Category");
            sourceSheet.Cells["B1"].PutValue("Value");

            // Data rows 2‑4 (original chart data)
            sourceSheet.Cells["A2"].PutValue("A");
            sourceSheet.Cells["A3"].PutValue("B");
            sourceSheet.Cells["A4"].PutValue("C");
            sourceSheet.Cells["B2"].PutValue(10);
            sourceSheet.Cells["B3"].PutValue(20);
            sourceSheet.Cells["B4"].PutValue(30);

            // Additional rows 7‑9 (data for the cloned chart)
            sourceSheet.Cells["A7"].PutValue("A");
            sourceSheet.Cells["A8"].PutValue("B");
            sourceSheet.Cells["A9"].PutValue("C");
            sourceSheet.Cells["B7"].PutValue(15);
            sourceSheet.Cells["B8"].PutValue(25);
            sourceSheet.Cells["B9"].PutValue(35);

            // -------------------------------------------------
            // 2. Create a chart on the source worksheet
            // -------------------------------------------------
            int srcChartIdx = sourceSheet.Charts.Add(ChartType.Column, 5, 0, 15, 5);
            Chart srcChart = sourceSheet.Charts[srcChartIdx];

            // Set the original data range
            srcChart.NSeries.Add("B2:B4", true);          // Values
            srcChart.NSeries.CategoryData = "A2:A4";     // Categories

            // Some visual properties (optional)
            srcChart.Title.Text = "Original Data";
            srcChart.ShowLegend = true;
            srcChart.Style = 2; // Built‑in style

            // -------------------------------------------------
            // 3. Clone the chart into the target worksheet
            // -------------------------------------------------
            // Add a new chart with the same type as the source chart
            int cloneChartIdx = targetSheet.Charts.Add(srcChart.Type, 5, 0, 15, 5);
            Chart cloneChart = targetSheet.Charts[cloneChartIdx];

            // Copy visual properties from the source chart
            cloneChart.Title.Text = srcChart.Title.Text + " (Cloned)";
            cloneChart.ShowLegend = srcChart.ShowLegend;
            cloneChart.Style = srcChart.Style;
            cloneChart.PlotArea.Area.ForegroundColor = srcChart.PlotArea.Area.ForegroundColor;
            cloneChart.PlotArea.Border.IsVisible = srcChart.PlotArea.Border.IsVisible;

            // Modify the data source for the cloned chart
            // Here we point to the rows 7‑9 instead of 2‑4
            cloneChart.NSeries.Add("B7:B9", true);          // Values
            cloneChart.NSeries.CategoryData = "A7:A9";     // Categories

            // -------------------------------------------------
            // 4. Save the workbook
            // -------------------------------------------------
            try
            {
                workbook.Save(outputPath, SaveFormat.Xlsx);
                Console.WriteLine($"Workbook saved successfully to '{outputPath}'.");
            }
            catch (Exception ex)
            {
                Console.WriteLine("Error while saving the workbook:");
                Console.WriteLine(ex.Message);
            }

            // -------------------------------------------------
            // 5. Optional: Open the file automatically (Windows only)
            // -------------------------------------------------
            try
            {
                System.Diagnostics.Process.Start(new System.Diagnostics.ProcessStartInfo
                {
                    FileName = outputPath,
                    UseShellExecute = true
                });
            }
            catch
            {
                // Ignored – not critical if the file cannot be opened automatically
            }
        }
    }
}
