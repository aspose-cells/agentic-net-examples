using System;
using System.IO;
using System.Drawing;
using Aspose.Cells;
using Aspose.Cells.Charts;
using Aspose.Cells.Rendering;
using Aspose.Cells.Drawing;

namespace TimelineMilestoneSvgDemo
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

                // 2. Populate sample data for a timeline chart
                //    Column A – Dates (milestones)
                //    Column B – Values (numeric indicator)
                sheet.Cells["A1"].PutValue("Date");
                sheet.Cells["B1"].PutValue("Value");

                DateTime startDate = new DateTime(2023, 1, 1);
                for (int i = 0; i < 5; i++)
                {
                    sheet.Cells[i + 1, 0].PutValue(startDate.AddMonths(i * 3)); // A2:A6
                    sheet.Cells[i + 1, 1].PutValue(i + 1);                    // B2:B6
                }

                // 3. Add a line chart (Timeline chart type is not available in Aspose.Cells)
                int chartIndex = sheet.Charts.Add(ChartType.Line, 7, 0, 25, 10);
                Chart chart = sheet.Charts[chartIndex];

                // 4. Set the data source for the chart
                chart.SetChartDataRange("A1:B6", true);

                // 5. (Optional) Customize the series marker to appear as a milestone icon.
                //    Marker customization may not be supported in older versions, so we skip it
                //    to keep the code compatible with all Aspose.Cells releases.

                // 6. Adjust chart title and axis labels for clarity
                chart.Title.Text = "Project Milestones Timeline";
                chart.Title.Font.Size = 14;
                chart.CategoryAxis.Title.Text = "Date";
                chart.ValueAxis.Title.Text = "Milestone Index";

                // 7. Prepare SVG rendering options
                ImageOrPrintOptions options = new ImageOrPrintOptions
                {
                    ImageType = ImageType.Svg,   // Output format
                    OnePagePerSheet = true,      // Render the whole sheet on a single page
                    HorizontalResolution = 300,
                    VerticalResolution = 300
                };

                // 8. Render the worksheet (which contains the chart) to SVG
                SheetRender renderer = new SheetRender(sheet, options);
                string outputPath = Path.Combine(Environment.CurrentDirectory, "TimelineMilestones.svg");

                // Ensure the output directory exists
                string outputDir = Path.GetDirectoryName(outputPath);
                if (!string.IsNullOrEmpty(outputDir) && !Directory.Exists(outputDir))
                {
                    Directory.CreateDirectory(outputDir);
                }

                renderer.ToImage(0, outputPath);

                Console.WriteLine($"Timeline chart saved as SVG at: {outputPath}");
            }
            catch (Exception ex)
            {
                Console.WriteLine("An error occurred while creating the timeline SVG:");
                Console.WriteLine(ex.Message);
            }
        }
    }
}