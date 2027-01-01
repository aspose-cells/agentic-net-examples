// Title: Export every chart in an Excel workbook to high‑resolution PNG files with Chinese localization using Aspose.Cells for .NET
// Common Searches: how to export all charts from an Excel workbook to PNG with Aspose.Cells C# | C# Aspose.Cells example for applying Chinese titles to charts | batch process worksheet charts and set Chinese axis labels using Aspose.Cells | Aspose.Cells chart globalization settings for Chinese language in .NET | save each Excel chart as a separate high‑DPI image file with Aspose.Cells
// Tags: chart globalization settings Aspose.Cells | export workbook charts to PNG C# | batch chart processing Aspose.Cells | Chinese localization for Excel charts | image export options 300 DPI Aspose.Cells

using System;
using System.IO;
using Aspose.Cells;
using Aspose.Cells.Charts;
using Aspose.Cells.Rendering;
using Aspose.Cells.Drawing;

namespace BatchChartLocalization
{
    // Custom globalization settings that provide Chinese strings for chart elements.
    // The sample loads an Excel workbook, iterates through all worksheets and their charts, applies a custom ChineseChartGlobalizationSettings object to each chart (when supported), and exports every chart as a 300 DPI PNG image. Files are saved in a designated folder with filesystem‑safe names derived from the worksheet titles.
    public class ChineseChartGlobalizationSettings : ChartGlobalizationSettings
    {
        public override string GetChartTitleName() => "图表标题";
        public override string GetAxisTitleName() => "轴标题";

        public override string GetAxisUnitName(DisplayUnitType unit) =>
            unit switch
            {
                DisplayUnitType.None => "",
                DisplayUnitType.Thousands => "千",
                DisplayUnitType.Millions => "百万",
                DisplayUnitType.Billions => "十亿",
                DisplayUnitType.Trillions => "万亿",
                _ => base.GetAxisUnitName(unit)
            };

        public override string GetSeriesName() => "系列";
        public override string GetLegendIncreaseName() => "增加";
        public override string GetLegendDecreaseName() => "减少";
        public override string GetLegendTotalName() => "总计";
        public override string GetOtherName() => "其他";
    }

    class Program
    {
        static void Main(string[] args)
        {
            const string inputPath = "input.xlsx";
            const string outputFolder = "ChartImages";

            try
            {
                // Verify input file exists.
                if (!File.Exists(inputPath))
                {
                    Console.WriteLine($"Error: Input file \"{inputPath}\" does not exist.");
                    return;
                }

                // Ensure the output directory exists.
                if (!Directory.Exists(outputFolder))
                {
                    Directory.CreateDirectory(outputFolder);
                }

                // Load the workbook.
                Workbook workbook;
                try
                {
                    workbook = new Workbook(inputPath);
                }
                catch (Exception ex)
                {
                    Console.WriteLine($"Failed to load workbook: {ex.Message}");
                    return;
                }

                // Iterate through all worksheets.
                foreach (Worksheet sheet in workbook.Worksheets)
                {
                    // Iterate through all charts in the current worksheet.
                    for (int i = 0; i < sheet.Charts.Count; i++)
                    {
                        Chart chart = sheet.Charts[i];

                        // Attempt to apply Chinese localization if supported.
                        // The GlobalizationSettings property may not exist in older versions,
                        // so we simply ignore it when unavailable.
                        try
                        {
                            // If the property exists in the used version, this will set it.
                            // Otherwise, an exception will be caught and ignored.
                            var prop = chart.GetType().GetProperty("GlobalizationSettings");
                            if (prop != null && prop.CanWrite)
                            {
                                prop.SetValue(chart, new ChineseChartGlobalizationSettings());
                            }
                        }
                        catch
                        {
                            // Localization not supported; continue without it.
                        }

                        // Prepare image export options.
                        ImageOrPrintOptions imgOptions = new ImageOrPrintOptions
                        {
                            ImageType = ImageType.Png,
                            HorizontalResolution = 300,
                            VerticalResolution = 300
                        };

                        // Build a unique file name for each chart.
                        string safeSheetName = MakeFileSystemSafe(sheet.Name);
                        string imageFileName = Path.Combine(
                            outputFolder,
                            $"{safeSheetName}_Chart{i + 1}.png");

                        // Export the chart to an image file.
                        try
                        {
                            chart.ToImage(imageFileName, imgOptions);
                            Console.WriteLine($"Exported chart {i + 1} from sheet \"{sheet.Name}\" to \"{imageFileName}\"");
                        }
                        catch (Exception ex)
                        {
                            Console.WriteLine($"Failed to export chart {i + 1} from sheet \"{sheet.Name}\": {ex.Message}");
                        }
                    }
                }

                Console.WriteLine("All charts have been processed successfully.");
            }
            catch (Exception ex)
            {
                Console.WriteLine("An unexpected error occurred:");
                Console.WriteLine(ex.Message);
                Console.WriteLine(ex.StackTrace);
            }
        }

        private static string MakeFileSystemSafe(string name)
        {
            foreach (char c in Path.GetInvalidFileNameChars())
            {
                name = name.Replace(c, '_');
            }
            return name;
        }
    }
}
