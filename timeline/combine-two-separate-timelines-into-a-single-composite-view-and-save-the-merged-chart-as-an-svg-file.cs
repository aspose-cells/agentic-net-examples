using System;
using System.IO;
using Aspose.Cells;
using Aspose.Cells.Charts;
using Aspose.Cells.Drawing;
using Aspose.Cells.Rendering;

namespace MergeTimelinesToSvg
{
    class Program
    {
        static void Main(string[] args)
        {
            try
            {
                // 1. Create a new workbook and get the first worksheet
                Workbook workbook = new Workbook();
                Worksheet sheet = workbook.Worksheets[0];

                // 2. Populate data for two separate timelines
                // Timeline 1 (Project A)
                sheet.Cells["A1"].PutValue("Date");
                sheet.Cells["B1"].PutValue("Project A");
                sheet.Cells["A2"].PutValue(new DateTime(2023, 1, 1));
                sheet.Cells["A3"].PutValue(new DateTime(2023, 2, 1));
                sheet.Cells["A4"].PutValue(new DateTime(2023, 3, 1));
                sheet.Cells["B2"].PutValue(10);
                sheet.Cells["B3"].PutValue(20);
                sheet.Cells["B4"].PutValue(30);

                // Timeline 2 (Project B)
                sheet.Cells["C1"].PutValue("Project B");
                sheet.Cells["C2"].PutValue(15);
                sheet.Cells["C3"].PutValue(25);
                sheet.Cells["C4"].PutValue(35);

                // 3. Create a scatter chart (lines) that will hold both timelines
                int chartIndex = sheet.Charts.Add(ChartType.Scatter, 6, 0, 20, 10);
                Chart chart = sheet.Charts[chartIndex];
                chart.Title.Text = "Combined Timelines";

                // 4. Add first series (Project A) – X values are dates, Y values are from column B
                int seriesIdxA = chart.NSeries.Add("B2:B4", true);
                Series seriesA = chart.NSeries[seriesIdxA];
                seriesA.Name = "Project A";
                seriesA.XValues = "A2:A4";   // Category (X) data
                seriesA.Values = "B2:B4";    // Y values

                // 5. Add second series (Project B) – X values are the same dates, Y values from column C
                int seriesIdxB = chart.NSeries.Add("C2:C4", true);
                Series seriesB = chart.NSeries[seriesIdxB];
                seriesB.Name = "Project B";
                seriesB.XValues = "A2:A4";
                seriesB.Values = "C2:C4";

                // Optional: format the chart for better visibility
                chart.PlotArea.Area.ForegroundColor = System.Drawing.Color.White;
                chart.PlotArea.Area.BackgroundColor = System.Drawing.Color.LightYellow;
                chart.Legend.Position = LegendPositionType.Bottom;

                // 6. Prepare image options for SVG output
                ImageOrPrintOptions imgOptions = new ImageOrPrintOptions
                {
                    ImageType = ImageType.Svg,
                    OnePagePerSheet = true
                    // SvgCssPrefix is obsolete; omitted for brevity
                };

                // 7. Render the chart to an SVG file
                string outputPath = "CombinedTimelines.svg";
                string fullOutputPath = Path.GetFullPath(outputPath);
                string outputDir = Path.GetDirectoryName(fullOutputPath) ?? Directory.GetCurrentDirectory();

                if (!Directory.Exists(outputDir))
                {
                    Directory.CreateDirectory(outputDir);
                }

                using (FileStream fs = new FileStream(fullOutputPath, FileMode.Create, FileAccess.Write))
                {
                    chart.ToImage(fs, imgOptions);
                }

                Console.WriteLine($"Merged timeline chart saved successfully as SVG: {fullOutputPath}");
            }
            catch (Exception ex)
            {
                Console.Error.WriteLine("An error occurred while creating the merged timeline SVG:");
                Console.Error.WriteLine(ex.Message);
                Console.Error.WriteLine(ex.StackTrace);
            }
        }
    }
}