using System;
using Aspose.Cells;
using Aspose.Cells.Charts;

namespace ChartJapaneseSettingsDemo
{
    // Custom globalization settings for Japanese axis titles
    public class ChartJapaneseSettings : ChartGlobalizationSettings
    {
        // Returns Japanese text for the specified axis ("X" or "Y")
        public string GetAxisTitle(string axis)
        {
            if (string.Equals(axis, "X", StringComparison.OrdinalIgnoreCase))
            {
                // X-axis title in Japanese
                return "X軸";
            }
            else if (string.Equals(axis, "Y", StringComparison.OrdinalIgnoreCase))
            {
                // Y-axis title in Japanese
                return "Y軸";
            }
            else
            {
                // Fallback to base implementation if axis is unknown
                return base.GetAxisTitleName();
            }
        }

        // Optionally override the generic axis title name method
        public override string GetAxisTitleName()
        {
            // Provide a generic Japanese axis title (used as fallback)
            return "軸タイトル";
        }
    }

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
                sheet.Cells["A1"].PutValue("カテゴリ");
                sheet.Cells["A2"].PutValue("A");
                sheet.Cells["A3"].PutValue("B");
                sheet.Cells["A4"].PutValue("C");

                sheet.Cells["B1"].PutValue("値");
                sheet.Cells["B2"].PutValue(10);
                sheet.Cells["B3"].PutValue(20);
                sheet.Cells["B4"].PutValue(30);

                // Add a column chart
                int chartIndex = sheet.Charts.Add(ChartType.Column, 5, 0, 20, 8);
                Chart chart = sheet.Charts[chartIndex];

                // Set the data source for the chart
                chart.NSeries.Add("B2:B4", true);
                chart.NSeries.CategoryData = "A2:A4";

                // Create an instance of the custom Japanese settings
                ChartJapaneseSettings jpSettings = new ChartJapaneseSettings();

                // Apply Japanese titles to the axes
                chart.CategoryAxis.Title.Text = jpSettings.GetAxisTitle("X");
                chart.ValueAxis.Title.Text = jpSettings.GetAxisTitle("Y");

                // Optionally set a chart title using the generic method
                chart.Title.Text = jpSettings.GetAxisTitleName();

                // Save the workbook to a file
                string outputPath = "ChartJapaneseSettingsDemo.xlsx";
                workbook.Save(outputPath);

                Console.WriteLine($"Workbook saved successfully to '{outputPath}'.");
                Console.WriteLine($"X Axis Title: {chart.CategoryAxis.Title.Text}");
                Console.WriteLine($"Y Axis Title: {chart.ValueAxis.Title.Text}");
                Console.WriteLine($"Chart Title: {chart.Title.Text}");
            }
            catch (Exception ex)
            {
                Console.WriteLine("An error occurred while creating the chart:");
                Console.WriteLine(ex.Message);
            }
        }
    }
}