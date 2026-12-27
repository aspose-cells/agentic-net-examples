using System;
using Aspose.Cells;
using Aspose.Cells.Charts;

namespace ChartJapaneseLocalizationDemo
{
    // Custom globalization settings for charts that provide Japanese translations.
    public class ChartJapaneseSettings : ChartGlobalizationSettings
    {
        // Axis title (e.g., X‑axis, Y‑axis)
        public override string GetAxisTitleName()
        {
            return "軸タイトル";
        }

        // Axis unit name – the method receives the unit type, we return a generic Japanese word.
        public override string GetAxisUnitName(DisplayUnitType unitType)
        {
            // You could switch on unitType to provide more specific translations if needed.
            return "単位";
        }

        // Chart title
        public override string GetChartTitleName()
        {
            return "チャートタイトル";
        }

        // Legend entries
        public override string GetLegendDecreaseName()
        {
            return "減少";
        }

        public override string GetLegendIncreaseName()
        {
            return "増加";
        }

        public override string GetLegendTotalName()
        {
            return "合計";
        }

        // "Other" label used in some chart types
        public override string GetOtherName()
        {
            return "その他";
        }

        // Series name
        public override string GetSeriesName()
        {
            return "系列";
        }
    }

    class Program
    {
        static void Main(string[] args)
        {
            try
            {
                // Create a new workbook.
                Workbook workbook = new Workbook();

                // Access the first worksheet.
                Worksheet sheet = workbook.Worksheets[0];

                // Populate sample data for the chart.
                sheet.Cells["A1"].PutValue("カテゴリ");
                sheet.Cells["A2"].PutValue("りんご");
                sheet.Cells["A3"].PutValue("オレンジ");
                sheet.Cells["A4"].PutValue("バナナ");

                sheet.Cells["B1"].PutValue("売上");
                sheet.Cells["B2"].PutValue(1200);
                sheet.Cells["B3"].PutValue(800);
                sheet.Cells["B4"].PutValue(1500);

                // Add a column chart.
                int chartIndex = sheet.Charts.Add(ChartType.Column, 6, 0, 20, 8);
                Chart chart = sheet.Charts[chartIndex];

                // Set the data range for the chart.
                chart.NSeries.Add("B2:B4", true);
                chart.NSeries.CategoryData = "A2:A4";

                // Apply Japanese strings manually (ChartGlobalizationSettings property is not available in this version).
                chart.Title.Text = "チャートタイトル";
                chart.ValueAxis.Title.Text = "軸タイトル";
                chart.CategoryAxis.Title.Text = "軸タイトル";

                // Save the workbook.
                string outputPath = "ChartJapaneseLocalization.xlsx";
                workbook.Save(outputPath);

                Console.WriteLine($"Workbook saved to '{outputPath}'.");
            }
            catch (Exception ex)
            {
                Console.WriteLine($"An error occurred: {ex.Message}");
            }
        }
    }
}