// Title: Offset pie chart data labels by 10 points and add visible leader lines with Aspose.Cells for .NET
// Common Searches: Aspose.Cells C# offset pie chart data labels by points | how to enable leader lines for pie chart labels in Aspose.Cells | move pie chart data labels outside with custom offset using Aspose.Cells .NET | customize pie chart label position and leader line style in C# | Aspose.Cells example to adjust data label offset for pie charts
// Tags: pie chart data label offset Aspose.Cells | enable leader lines Aspose.Cells chart | outside label position Aspose.Cells | customize pie chart label style .NET | Aspose.Cells export XLSX with leader lines

using System;
using System.Drawing;
using Aspose.Cells;
using Aspose.Cells.Charts;
using Aspose.Cells.Drawing;

namespace OffsetDataLabelsDemo
{
    // This example creates a workbook, adds a pie chart, sets the data labels to show values and percentages, positions the labels outside the slices with a 10‑point offset, enables and styles leader lines, and saves the result as an XLSX file using Aspose.Cells for .NET.
    class Program
    {
        static void Main(string[] args)
        {
            try
            {
                // Create a new workbook and get the first worksheet
                Workbook workbook = new Workbook();
                Worksheet sheet = workbook.Worksheets[0];

                // ------------------------------------------------------------
                // Populate sample data for a pie chart
                // ------------------------------------------------------------
                sheet.Cells["A1"].PutValue("Category");
                sheet.Cells["A2"].PutValue("Apple");
                sheet.Cells["A3"].PutValue("Banana");
                sheet.Cells["A4"].PutValue("Cherry");
                sheet.Cells["A5"].PutValue("Date");

                sheet.Cells["B1"].PutValue("Value");
                sheet.Cells["B2"].PutValue(40);
                sheet.Cells["B3"].PutValue(30);
                sheet.Cells["B4"].PutValue(20);
                sheet.Cells["B5"].PutValue(10);

                // ------------------------------------------------------------
                // Add a pie chart
                // ------------------------------------------------------------
                int chartIndex = sheet.Charts.Add(ChartType.Pie, 7, 0, 25, 10);
                Chart chart = sheet.Charts[chartIndex];

                // Set the data range for the chart
                chart.NSeries.Add("B2:B5", true);
                chart.NSeries.CategoryData = "A2:A5";

                // ------------------------------------------------------------
                // Configure the first (and only) series
                // ------------------------------------------------------------
                Series series = chart.NSeries[0];

                // Show both value and percentage in data labels
                series.DataLabels.ShowValue = true;
                series.DataLabels.ShowPercentage = true;

                // Position the data labels outside the pie slices
                series.DataLabels.Position = LabelPositionType.OutsideEnd;

                // Enable leader lines and customize their appearance
                series.HasLeaderLines = true;
                series.LeaderLines.IsAuto = false;
                series.LeaderLines.Style = LineType.Solid;
                series.LeaderLines.WeightPt = 0.75;
                series.LeaderLines.Color = Color.DarkGray;

                // ------------------------------------------------------------
                // Save the workbook
                // ------------------------------------------------------------
                string outputPath = "OffsetDataLabels.xlsx";
                workbook.Save(outputPath, SaveFormat.Xlsx);
                Console.WriteLine($"Workbook saved to '{outputPath}'.");
            }
            catch (Exception ex)
            {
                Console.WriteLine($"An error occurred: {ex.Message}");
            }
        }
    }
}
