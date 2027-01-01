// Title: How to subclass ChartGlobalizationSettings to add Chinese localization for Aspose.Cells charts in C#
// Common Searches: C# Aspose.Cells chart localization to Chinese using ChartGlobalizationSettings subclass | override GetAxisTitleName to provide Chinese axis titles in Aspose.Cells charts | map DisplayUnitType values to Chinese unit strings for Aspose.Cells charts | set Chinese legend and series names in an Aspose.Cells column chart | save an Excel workbook with Chinese chart labels using Aspose.Cells C#
// Tags: chartglobalizationsettings chinese subclass | aspose.cells chart axis title translation csharp | aspose.cells displayunittype chinese mapping | aspose.cells legend entry localization | aspose.cells column chart chinese labels

using System;
using Aspose.Cells;
using Aspose.Cells.Charts;

namespace ChartChineseLocalizationDemo
{
    // Subclass of ChartGlobalizationSettings providing Chinese translations
    // The example defines a ChartChineseSettings class that inherits from ChartGlobalizationSettings and overrides methods to return Chinese strings for axis titles, axis units, chart title, legend entries, and series name. It creates a workbook, adds sample data, builds a column chart, applies the Chinese strings via the subclass, and saves the workbook as an Excel file.
    public class ChartChineseSettings : ChartGlobalizationSettings
    {
        // Axis title (e.g., X‑Axis, Y‑Axis)
        public override string GetAxisTitleName()
        {
            return "轴标题";
        }

        // Axis unit name – map the DisplayUnitType to a Chinese description
        public override string GetAxisUnitName(DisplayUnitType unit)
        {
            // Simple mapping; you can extend this to cover all enum values as needed
            switch (unit)
            {
                case DisplayUnitType.None: return "";
                case DisplayUnitType.Hundreds: return "百";
                case DisplayUnitType.Thousands: return "千";
                case DisplayUnitType.TenThousands: return "万";
                case DisplayUnitType.HundredThousands: return "十万";
                case DisplayUnitType.Millions: return "百万";
                case DisplayUnitType.TenMillions: return "千万";
                case DisplayUnitType.HundredMillions: return "亿";
                case DisplayUnitType.Billions: return "十亿";
                case DisplayUnitType.Trillions: return "万亿";
                default: return unit.ToString();
            }
        }

        // Chart title
        public override string GetChartTitleName()
        {
            return "图表标题";
        }

        // Legend entries
        public override string GetLegendDecreaseName()
        {
            return "减少";
        }

        public override string GetLegendIncreaseName()
        {
            return "增加";
        }

        public override string GetLegendTotalName()
        {
            return "总计";
        }

        // "Other" label used in some chart types
        public override string GetOtherName()
        {
            return "其他";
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
                // 1. Create a new workbook and get the first worksheet
                Workbook workbook = new Workbook();
                Worksheet sheet = workbook.Worksheets[0];

                // 2. Populate sample data for the chart
                sheet.Cells["A1"].PutValue("类别");
                sheet.Cells["A2"].PutValue("第一组");
                sheet.Cells["A3"].PutValue("第二组");
                sheet.Cells["A4"].PutValue("第三组");

                sheet.Cells["B1"].PutValue("数值");
                sheet.Cells["B2"].PutValue(120);
                sheet.Cells["B3"].PutValue(85);
                sheet.Cells["B4"].PutValue(150);

                // 3. Add a column chart
                int chartIndex = sheet.Charts.Add(ChartType.Column, 6, 0, 20, 8);
                Chart chart = sheet.Charts[chartIndex];

                // 4. Set the data source for the chart
                chart.NSeries.Add("B2:B4", true);
                chart.NSeries.CategoryData = "A2:A4";

                // 5. Create an instance of the Chinese globalization settings
                ChartChineseSettings chineseSettings = new ChartChineseSettings();

                // 6. Apply Chinese strings to the chart using the settings
                chart.Title.Text = chineseSettings.GetChartTitleName();
                chart.Title.Font.Color = System.Drawing.Color.DarkBlue;

                chart.ValueAxis.Title.Text = chineseSettings.GetAxisTitleName();
                chart.CategoryAxis.Title.Text = chineseSettings.GetAxisTitleName();

                // Example of using other localized strings
                chart.Legend.Position = LegendPositionType.Right;
                chart.Legend.Font.Color = System.Drawing.Color.Black;
                chart.Legend.Font.Size = 10;

                // The legend entries themselves are derived from series names;
                // we set a custom series name using the Chinese translation.
                chart.NSeries[0].Name = chineseSettings.GetSeriesName();

                // 7. Save the workbook to a file
                string outputPath = "ChartChineseLocalization.xlsx";
                workbook.Save(outputPath);

                Console.WriteLine($"Workbook saved successfully to '{outputPath}'.");
            }
            catch (Exception ex)
            {
                Console.WriteLine("An error occurred while creating the chart with Chinese localization:");
                Console.WriteLine(ex.Message);
            }
        }
    }
}
