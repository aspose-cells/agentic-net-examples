// Title: How to verify pie chart leader lines are visible after moving data labels outside using Aspose.Cells for .NET
// Common Searches: Aspose.Cells C# check if leader lines are enabled for a pie chart series | C# offset pie chart data labels to outside and confirm leader line visibility with Aspose.Cells | Read series.HasLeaderLines property after customizing leader line style in Aspose.Cells | Verify leader line settings programmatically in an Aspose.Cells generated Excel file | Determine leader line auto flag status for a chart series using Aspose.Cells .NET
// Tags: pie chart leader lines verification Aspose.Cells | series.HasLeaderLines C# example | custom leader line style Aspose.Cells .NET | outside data label position pie chart Aspose.Cells | leader line property inspection Excel .NET

using System;
using Aspose.Cells;
using Aspose.Cells.Charts;
using Aspose.Cells.Drawing;
using System.Drawing;

namespace LeaderLinesVerification
{
    // The example creates a workbook, adds a pie chart, enables and customizes leader lines, positions data labels outside the slices, saves the file, and then reads the series.HasLeaderLines flag and other leader‑line properties to confirm they are visible and correctly configured.
    class Program
    {
        static void Main(string[] args)
        {
            try
            {
                // 1. Create a new workbook and get the first worksheet
                Workbook workbook = new Workbook();
                Worksheet sheet = workbook.Worksheets[0];

                // 2. Populate sample data for a pie chart
                sheet.Cells["A1"].PutValue("Category");
                sheet.Cells["A2"].PutValue("Apple");
                sheet.Cells["A3"].PutValue("Banana");
                sheet.Cells["A4"].PutValue("Cherry");

                sheet.Cells["B1"].PutValue("Value");
                sheet.Cells["B2"].PutValue(30);
                sheet.Cells["B3"].PutValue(45);
                sheet.Cells["B4"].PutValue(25);

                // 3. Add a pie chart to the worksheet
                int chartIndex = sheet.Charts.Add(ChartType.Pie, 6, 0, 20, 8);
                Chart chart = sheet.Charts[chartIndex];

                // 4. Set the data source for the chart
                chart.NSeries.Add("B2:B4", true);          // Values
                chart.NSeries.CategoryData = "A2:A4";      // Categories

                // 5. Access the first series (the only one in this case)
                Series series = chart.NSeries[0];

                // 6. Enable leader lines for the series
                series.HasLeaderLines = true;

                // 7. Configure data labels and offset them (positioned outside the pie)
                series.DataLabels.ShowValue = true;
                series.DataLabels.Position = LabelPositionType.OutsideEnd; // Offsets the label
                // Optional: customize the leader line appearance
                series.LeaderLines.IsAuto = false;
                series.LeaderLines.Style = LineType.Solid;
                series.LeaderLines.WeightPt = 1.0;
                series.LeaderLines.Color = Color.DarkGray;

                // 8. Save the workbook (optional, just to see the result in Excel)
                string outputPath = "LeaderLinesVerification.xlsx";
                workbook.Save(outputPath, SaveFormat.Xlsx);
                Console.WriteLine($"Workbook saved to '{outputPath}'.");

                // 9. Verify leader lines visibility by checking the HasLeaderLines property
                bool leaderLinesVisible = series.HasLeaderLines;
                Console.WriteLine($"Leader lines enabled? {leaderLinesVisible}");

                // 10. Additional verification: ensure the leader line is not set to auto (customized)
                Console.WriteLine($"LeaderLines.IsAuto = {series.LeaderLines.IsAuto}");
                Console.WriteLine($"LeaderLines.Style = {series.LeaderLines.Style}");
                Console.WriteLine($"LeaderLines.WeightPt = {series.LeaderLines.WeightPt}");
                Console.WriteLine($"LeaderLines.Color = {series.LeaderLines.Color}");
            }
            catch (Exception ex)
            {
                Console.WriteLine("An error occurred:");
                Console.WriteLine(ex.Message);
            }
        }
    }
}
