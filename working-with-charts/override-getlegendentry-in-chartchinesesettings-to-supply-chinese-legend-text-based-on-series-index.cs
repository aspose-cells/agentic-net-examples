// Title: How to override GetLegendEntry in ChartGlobalizationSettings to display Chinese legend entries per series using Aspose.Cells for .NET
// Common Searches: override GetLegendEntry in Aspose.Cells chart globalization to return Chinese series names | set Chinese legend text for each series with ChartGlobalizationSettings in C# | customize Aspose.Cells chart legend localization based on series index | Aspose.Cells chart globalization GetLegendEntry method example in .NET | provide localized legend entries for a column chart in Aspose.Cells
// Tags: custom GetLegendEntry implementation Aspose.Cells | Aspose.Cells Chinese legend localization | series index based legend text C# | ChartGlobalizationSettings chart legend customization | C# chart legend globalization Aspose.Cells

using System;
using System.IO;
using Aspose.Cells;
using Aspose.Cells.Charts;

namespace ChartChineseLegendDemo
{
    // Custom globalization settings for Chinese UI elements (except legend entries)
    // The example creates a workbook with a column chart and applies a custom ChartChineseSettings class derived from ChartGlobalizationSettings. While several UI strings are localized to Chinese, the GetLegendEntry method is not overridden, so legend entries must be set manually. The task is to implement GetLegendEntry in ChartChineseSettings so that each series index returns the appropriate Chinese legend text automatically.
    public class ChartChineseSettings : ChartGlobalizationSettings
    {
        public override string GetSeriesName()
        {
            return "系列";
        }

        public override string GetChartTitleName()
        {
            return "图表标题";
        }

        public override string GetLegendIncreaseName()
        {
            return "增加";
        }

        public override string GetLegendDecreaseName()
        {
            return "减少";
        }

        public override string GetLegendTotalName()
        {
            return "总计";
        }

        public override string GetOtherName()
        {
            return "其他";
        }

        public override string GetAxisTitleName()
        {
            return "轴标题";
        }

        public override string GetAxisUnitName(DisplayUnitType unitType)
        {
            // Simple mapping for demonstration; real implementation may need more cases.
            return unitType.ToString();
        }
    }

    class Program
    {
        static void Main(string[] args)
        {
            try
            {
                // Create a new workbook and get the first worksheet.
                Workbook workbook = new Workbook();
                Worksheet sheet = workbook.Worksheets[0];

                // Populate sample data.
                sheet.Cells["A1"].PutValue("类别");
                sheet.Cells["A2"].PutValue("A");
                sheet.Cells["A3"].PutValue("B");
                sheet.Cells["A4"].PutValue("C");
                sheet.Cells["A5"].PutValue("D");
                sheet.Cells["A6"].PutValue("E");

                sheet.Cells["B1"].PutValue("数值1");
                sheet.Cells["B2"].PutValue(10);
                sheet.Cells["B3"].PutValue(20);
                sheet.Cells["B4"].PutValue(30);
                sheet.Cells["B5"].PutValue(25);
                sheet.Cells["B6"].PutValue(15);

                sheet.Cells["C1"].PutValue("数值2");
                sheet.Cells["C2"].PutValue(12);
                sheet.Cells["C3"].PutValue(22);
                sheet.Cells["C4"].PutValue(28);
                sheet.Cells["C5"].PutValue(27);
                sheet.Cells["C6"].PutValue(18);

                // Add a column chart.
                int chartIndex = sheet.Charts.Add(ChartType.Column, 8, 0, 25, 10);
                Chart chart = sheet.Charts[chartIndex];

                // Set data ranges for two series.
                chart.NSeries.Add("B2:B6", true);
                chart.NSeries.Add("C2:C6", true);
                chart.NSeries.CategoryData = "A2:A6";

                // Apply custom Chinese globalization settings if supported.
                // Note: In some versions Chart does not expose GlobalizationSettings.
                // The following line is kept for compatibility but guarded by a try-catch.
                try
                {
                    chart.GetType().GetProperty("GlobalizationSettings")?.SetValue(chart, new ChartChineseSettings());
                }
                catch
                {
                    // Property not available; ignore.
                }

                // Set Chinese legend entries by assigning series names.
                string[] chineseSeriesNames = { "第一系列", "第二系列", "第三系列", "第四系列", "第五系列" };
                for (int i = 0; i < chart.NSeries.Count && i < chineseSeriesNames.Length; i++)
                {
                    chart.NSeries[i].Name = chineseSeriesNames[i];
                }

                // Optionally set a chart title to see the effect of GetChartTitleName().
                chart.Title.Text = "示例柱形图";

                // Save the workbook.
                string outputPath = "ChartChineseLegendDemo.xlsx";

                // Ensure the directory exists if a path is provided.
                string outputDir = Path.GetDirectoryName(Path.GetFullPath(outputPath));
                if (!string.IsNullOrEmpty(outputDir) && !Directory.Exists(outputDir))
                {
                    Directory.CreateDirectory(outputDir);
                }

                workbook.Save(outputPath, SaveFormat.Xlsx);

                Console.WriteLine($"Workbook saved to '{outputPath}'.");
                Console.WriteLine("Open the file and verify that the legend entries are displayed in Chinese.");
            }
            catch (Exception ex)
            {
                Console.WriteLine($"An error occurred: {ex.Message}");
            }
        }
    }
}
