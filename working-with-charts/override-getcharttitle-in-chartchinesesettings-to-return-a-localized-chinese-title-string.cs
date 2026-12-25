using System;
using Aspose.Cells;
using Aspose.Cells.Charts;

namespace ChartChineseSettingsDemo
{
    // Custom globalization settings for charts that returns a Chinese title.
    public class ChartChineseSettings : ChartGlobalizationSettings
    {
        // Override the base method to provide a Chinese chart title.
        public override string GetChartTitleName()
        {
            // You can replace this with any localized string you need.
            return "图表标题";
        }
    }

    class Program
    {
        static void Main(string[] args)
        {
            try
            {
                // -----------------------------------------------------------------
                // 1. Create a new workbook and obtain the first worksheet.
                // -----------------------------------------------------------------
                Workbook workbook = new Workbook();
                Worksheet sheet = workbook.Worksheets[0];

                // -----------------------------------------------------------------
                // 2. Populate some sample data for the chart.
                // -----------------------------------------------------------------
                sheet.Cells["A1"].PutValue("类别");
                sheet.Cells["A2"].PutValue("第一组");
                sheet.Cells["A3"].PutValue("第二组");
                sheet.Cells["A4"].PutValue("第三组");

                sheet.Cells["B1"].PutValue("数值");
                sheet.Cells["B2"].PutValue(120);
                sheet.Cells["B3"].PutValue(85);
                sheet.Cells["B4"].PutValue(150);

                // -----------------------------------------------------------------
                // 3. Add a column chart to the worksheet.
                // -----------------------------------------------------------------
                int chartIndex = sheet.Charts.Add(ChartType.Column, 6, 0, 20, 10);
                Chart chart = sheet.Charts[chartIndex];

                // Bind data to the chart.
                chart.NSeries.Add("B2:B4", true);
                chart.NSeries.CategoryData = "A2:A4";

                // -----------------------------------------------------------------
                // 4. Use the custom ChartChineseSettings to obtain a Chinese title.
                // -----------------------------------------------------------------
                ChartChineseSettings chineseSettings = new ChartChineseSettings();
                string chineseTitle = chineseSettings.GetChartTitleName();

                // Apply the title to the chart.
                chart.Title.Text = chineseTitle;
                chart.Title.IsVisible = true;

                // -----------------------------------------------------------------
                // 5. Save the workbook to a file.
                // -----------------------------------------------------------------
                string outputPath = "ChartWithChineseTitle.xlsx";
                workbook.Save(outputPath);
                Console.WriteLine($"Workbook saved successfully to '{outputPath}'.");
                Console.WriteLine($"Chart title set to: {chineseTitle}");
            }
            catch (Exception ex)
            {
                Console.WriteLine("An error occurred:");
                Console.WriteLine(ex.Message);
            }
        }
    }
}