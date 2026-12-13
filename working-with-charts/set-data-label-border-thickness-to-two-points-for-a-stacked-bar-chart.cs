// Title: How to set a 2‑point border thickness for data labels in a stacked bar chart using Aspose.Cells for .NET
// Common Searches: Aspose.Cells C# set data label border thickness for stacked bar chart | change chart data label border weight to 2 points in Excel with Aspose.Cells | C# example of formatting data label borders in a stacked bar chart using Aspose.Cells | increase data label border size in Aspose.Cells generated Excel chart | set visible border and weight for chart series data labels in .NET Aspose.Cells
// Tags: Aspose.Cells data label border thickness | stacked bar chart label styling C# | chart series data label border weight Aspose | Excel chart formatting data labels .NET | set data label border visibility Aspose.Cells

using System;
using System.Drawing;
using Aspose.Cells;
using Aspose.Cells.Charts;
using Aspose.Cells.Drawing;

namespace SetDataLabelBorderThickness
{
    // The sample creates a workbook, adds a stacked horizontal bar chart, populates it with data, enables data labels for both series, and configures each label's border to be visible with a 2‑point thickness and black color before saving the file as an XLSX workbook.
    class Program
    {
        static void Main(string[] args)
        {
            try
            {
                // Create a new workbook and get the first worksheet
                Workbook workbook = new Workbook();
                Worksheet sheet = workbook.Worksheets[0];

                // Populate sample data for the stacked bar chart
                // Column A – Categories, Column B – Series 1, Column C – Series 2
                sheet.Cells["A1"].PutValue("Category");
                sheet.Cells["B1"].PutValue("Series 1");
                sheet.Cells["C1"].PutValue("Series 2");

                sheet.Cells["A2"].PutValue("Q1");
                sheet.Cells["A3"].PutValue("Q2");
                sheet.Cells["A4"].PutValue("Q3");
                sheet.Cells["A5"].PutValue("Q4");

                sheet.Cells["B2"].PutValue(30);
                sheet.Cells["B3"].PutValue(40);
                sheet.Cells["B4"].PutValue(20);
                sheet.Cells["B5"].PutValue(50);

                sheet.Cells["C2"].PutValue(20);
                sheet.Cells["C3"].PutValue(30);
                sheet.Cells["C4"].PutValue(25);
                sheet.Cells["C5"].PutValue(35);

                // Add a stacked bar chart to the worksheet
                // In Aspose.Cells the stacked horizontal bar chart is ChartType.BarStacked
                int chartIndex = sheet.Charts.Add(ChartType.BarStacked, 7, 0, 25, 10);
                Chart chart = sheet.Charts[chartIndex];

                // Set the data source for the chart
                chart.NSeries.Add("B2:B5", true);   // Series 1
                chart.NSeries.Add("C2:C5", false); // Series 2
                chart.NSeries.CategoryData = "A2:A5";

                // Enable data labels for the first series
                Series series1 = chart.NSeries[0];
                series1.DataLabels.ShowValue = true;          // Show the value inside the label
                series1.DataLabels.ShowCategoryName = false;  // Hide category name (optional)

                // Set the border thickness of the data labels to 2 points
                series1.DataLabels.Border.IsVisible = true;
                series1.DataLabels.Border.WeightPt = 2.0; // 2‑point thickness
                series1.DataLabels.Border.Color = Color.Black; // Optional: set border color

                // Repeat for the second series if needed
                Series series2 = chart.NSeries[1];
                series2.DataLabels.ShowValue = true;
                series2.DataLabels.Border.IsVisible = true;
                series2.DataLabels.Border.WeightPt = 2.0;
                series2.DataLabels.Border.Color = Color.Black;

                // Save the workbook to a file
                string outputPath = "StackedBarChart_WithDataLabelBorder.xlsx";
                workbook.Save(outputPath, SaveFormat.Xlsx);
                Console.WriteLine($"Workbook saved successfully to \"{outputPath}\".");
            }
            catch (Exception ex)
            {
                Console.WriteLine("Error: " + ex.Message);
            }
        }
    }
}
