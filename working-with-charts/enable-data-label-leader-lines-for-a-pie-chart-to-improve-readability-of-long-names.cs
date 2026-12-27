using System;
using System.Drawing;
using Aspose.Cells;
using Aspose.Cells.Charts;
using Aspose.Cells.Drawing;

class Program
{
    static void Main()
    {
        try
        {
            // Create a new workbook and get the first worksheet
            Workbook workbook = new Workbook();
            Worksheet sheet = workbook.Worksheets[0];

            // Populate data with long category names to demonstrate leader lines
            sheet.Cells["A1"].PutValue("Category");
            sheet.Cells["B1"].PutValue("Value");

            sheet.Cells["A2"].PutValue("International Sales – North America");
            sheet.Cells["A3"].PutValue("International Sales – Europe and Middle East");
            sheet.Cells["A4"].PutValue("International Sales – Asia Pacific and Oceania");
            sheet.Cells["A5"].PutValue("Domestic Sales – United States");

            sheet.Cells["B2"].PutValue(150);
            sheet.Cells["B3"].PutValue(120);
            sheet.Cells["B4"].PutValue(180);
            sheet.Cells["B5"].PutValue(200);

            // Add a pie chart to the worksheet
            int chartIndex = sheet.Charts.Add(ChartType.Pie, 7, 0, 25, 10);
            Chart pieChart = sheet.Charts[chartIndex];

            // Set the data range for the chart
            pieChart.NSeries.Add("B2:B5", true);
            pieChart.NSeries.CategoryData = "A2:A5";

            // Configure data labels to show category name and percentage
            Series series = pieChart.NSeries[0];
            series.DataLabels.ShowCategoryName = true;
            series.DataLabels.ShowPercentage = true;
            series.DataLabels.Position = LabelPositionType.OutsideEnd;

            // Enable leader lines for better readability of long names
            series.HasLeaderLines = true;

            // Optional: customize the appearance of the leader lines
            series.LeaderLines.IsAuto = false;
            series.LeaderLines.Style = LineType.Solid;
            series.LeaderLines.WeightPt = 1.0;
            series.LeaderLines.Color = Color.DarkGray;

            // Set a title for the chart
            pieChart.Title.Text = "Sales Distribution by Region";

            // Save the workbook
            string outputPath = "PieChartWithLeaderLines.xlsx";
            workbook.Save(outputPath, SaveFormat.Xlsx);
            Console.WriteLine($"Workbook saved successfully to '{outputPath}'.");
        }
        catch (Exception ex)
        {
            Console.WriteLine("An error occurred while creating the pie chart with leader lines:");
            Console.WriteLine(ex.Message);
        }
    }
}