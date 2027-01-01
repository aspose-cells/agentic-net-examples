using System;
using System.Drawing;
using Aspose.Cells;
using Aspose.Cells.Charts;
using Aspose.Cells.Drawing;   // Required for FillPattern and FillFormat

namespace RadarChartDataLabelsDemo
{
    class Program
    {
        static void Main(string[] args)
        {
            try
            {
                // Create a new workbook
                Workbook workbook = new Workbook();

                // Get the first worksheet and name it
                Worksheet sheet = workbook.Worksheets[0];
                sheet.Name = "Data";

                // Populate sample data
                // Categories in column A
                sheet.Cells["A1"].PutValue("Category");
                sheet.Cells["A2"].PutValue("Jan");
                sheet.Cells["A3"].PutValue("Feb");
                sheet.Cells["A4"].PutValue("Mar");

                // Series 1 values in column B
                sheet.Cells["B1"].PutValue("Series 1");
                sheet.Cells["B2"].PutValue(10);
                sheet.Cells["B3"].PutValue(20);
                sheet.Cells["B4"].PutValue(30);

                // Series 2 values in column C
                sheet.Cells["C1"].PutValue("Series 2");
                sheet.Cells["C2"].PutValue(15);
                sheet.Cells["C3"].PutValue(25);
                sheet.Cells["C4"].PutValue(35);

                // Series 3 values in column D
                sheet.Cells["D1"].PutValue("Series 3");
                sheet.Cells["D2"].PutValue(12);
                sheet.Cells["D3"].PutValue(22);
                sheet.Cells["D4"].PutValue(32);

                // Add a radar chart to the worksheet
                // Parameters: chart type, upper left row, upper left column, lower right row, lower right column
                int chartIndex = sheet.Charts.Add(ChartType.Radar, 6, 0, 26, 10);
                Chart radarChart = sheet.Charts[chartIndex];
                radarChart.Title.Text = "Radar Chart with Data Labels";

                // Use a transposed range for the series (plot by columns)
                radarChart.NSeries.Add("B2:D4", true);
                // Set the category (axis) labels from column A
                radarChart.NSeries.CategoryData = "A2:A4";

                // Enable data labels for each series
                foreach (Series ser in radarChart.NSeries)
                {
                    ser.DataLabels.ShowValue = true;               // Show numeric value
                    ser.DataLabels.ShowCategoryName = true;        // Show category name
                    ser.DataLabels.Position = LabelPositionType.Center; // Position inside the radar point
                    ser.DataLabels.IsAutoText = true;              // Let Excel decide the label text format
                }

                // Make the chart background transparent
                radarChart.PlotArea.Area.FillFormat.Pattern = FillPattern.None;

                // Save the workbook
                string outFile = "RadarChartDataLabels.xlsx";
                workbook.Save(outFile, SaveFormat.Xlsx);

                Console.WriteLine($"Workbook saved successfully to '{outFile}'.");
            }
            catch (Exception ex)
            {
                Console.WriteLine("An error occurred: " + ex.Message);
            }
        }
    }
}