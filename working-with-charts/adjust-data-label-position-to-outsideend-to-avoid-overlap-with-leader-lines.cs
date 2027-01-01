// Title: Set pie chart data labels to OutsideEnd and enable leader lines with Aspose.Cells for .NET (C#)
// Common Searches: Aspose.Cells C# how to position pie chart data labels outside end | add leader lines to pie chart data labels using Aspose.Cells in C# | prevent overlapping data labels in an Aspose.Cells pie chart | customize leader line style for chart labels with Aspose.Cells C# | show values and percentages on pie chart data labels in Aspose.Cells
// Tags: pie chart data label position OutsideEnd Aspose.Cells | enable leader lines Aspose.Cells chart C# | customize chart leader line appearance Aspose.Cells | display value and percentage labels Aspose.Cells pie chart | avoid data label overlap Aspose.Cells chart

using System;
using Aspose.Cells;
using Aspose.Cells.Charts;
using Aspose.Cells.Drawing;
using System.Drawing;

namespace AdjustDataLabelPosition
{
    // The example creates a workbook, adds a pie chart with sample data, enables data labels to show values and percentages, positions the labels at OutsideEnd, turns on leader lines, customizes their style, and saves the file as an XLSX document using Aspose.Cells for .NET.
    class Program
    {
        static void Main(string[] args)
        {
            try
            {
                // Create a new workbook and get the first worksheet
                Workbook workbook = new Workbook();
                Worksheet sheet = workbook.Worksheets[0];

                // Populate sample data for the chart
                sheet.Cells["A1"].PutValue("Category");
                sheet.Cells["A2"].PutValue("A");
                sheet.Cells["A3"].PutValue("B");
                sheet.Cells["A4"].PutValue("C");

                sheet.Cells["B1"].PutValue("Value");
                sheet.Cells["B2"].PutValue(10);
                sheet.Cells["B3"].PutValue(20);
                sheet.Cells["B4"].PutValue(30);

                // Add a pie chart to the worksheet
                int chartIndex = sheet.Charts.Add(ChartType.Pie, 5, 0, 20, 8);
                Chart chart = sheet.Charts[chartIndex];

                // Set the data range for the chart
                chart.NSeries.Add("B2:B4", true);
                chart.NSeries.CategoryData = "A2:A4";

                // Access the first series
                Series series = chart.NSeries[0];

                // Enable data labels and set their position to OutsideEnd
                series.DataLabels.ShowValue = true;
                series.DataLabels.ShowPercentage = true;
                series.DataLabels.Position = LabelPositionType.OutsideEnd;

                // Enable leader lines so the labels are connected to the slices
                series.HasLeaderLines = true;

                // Optional: customize leader line appearance
                series.LeaderLines.IsAuto = false;
                series.LeaderLines.Style = LineType.Solid;
                series.LeaderLines.WeightPt = 1.0;
                series.LeaderLines.Color = Color.DarkGray;

                // Save the workbook
                string outputPath = "AdjustedDataLabels.xlsx";
                workbook.Save(outputPath, SaveFormat.Xlsx);
                Console.WriteLine($"Workbook saved successfully to '{outputPath}'.");
            }
            catch (Exception ex)
            {
                Console.WriteLine("An error occurred while creating the chart:");
                Console.WriteLine(ex.Message);
            }
        }
    }
}
