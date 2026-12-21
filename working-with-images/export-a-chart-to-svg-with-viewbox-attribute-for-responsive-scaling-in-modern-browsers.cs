// Title: Export an Excel column chart to SVG with a viewBox for responsive scaling using Aspose.Cells in C#
// Common Searches: C# Aspose.Cells export chart to SVG with viewBox attribute | How to generate responsive SVG from Excel chart using Aspose.Cells | Enable SVGFitToViewPort when saving chart as SVG in Aspose.Cells .NET | Export column chart to SVG with viewBox using Aspose.Cells API | Aspose.Cells chart to SVG with viewBox for responsive web display
// Tags: Aspose.Cells SVG export settings | SVGFitToViewPort property | responsive SVG viewBox attribute | C# column chart SVG generation | ImageOrPrintOptions SVG configuration

using System;
using System.IO;
using Aspose.Cells;
using Aspose.Cells.Charts;
using Aspose.Cells.Drawing;
using Aspose.Cells.Rendering;

namespace ExportChartToSvgWithViewBox
{
    // The example creates a workbook, adds sample data and a column chart, configures ImageOrPrintOptions to produce SVG output with the SVGFitToViewPort flag enabled (adding a viewBox), exports the chart to an SVG file, and checks that the viewBox attribute is present for responsive scaling.
    class Program
    {
        static void Main(string[] args)
        {
            // -----------------------------------------------------------------
            // 1. Create a new workbook and add sample data for the chart.
            // -----------------------------------------------------------------
            Workbook workbook = new Workbook();
            Worksheet sheet = workbook.Worksheets[0];

            // Populate data
            sheet.Cells["A1"].PutValue("Category");
            sheet.Cells["B1"].PutValue("Value");
            sheet.Cells["A2"].PutValue("Jan");
            sheet.Cells["B2"].PutValue(120);
            sheet.Cells["A3"].PutValue("Feb");
            sheet.Cells["B3"].PutValue(150);
            sheet.Cells["A4"].PutValue("Mar");
            sheet.Cells["B4"].PutValue(180);
            sheet.Cells["A5"].PutValue("Apr");
            sheet.Cells["B5"].PutValue(130);

            // -----------------------------------------------------------------
            // 2. Add a column chart based on the data.
            // -----------------------------------------------------------------
            int chartIndex = sheet.Charts.Add(ChartType.Column, 7, 0, 20, 10);
            Chart chart = sheet.Charts[chartIndex];
            chart.NSeries.Add("B2:B5", true);
            chart.NSeries.CategoryData = "A2:A5";
            chart.Title.Text = "Quarterly Sales";

            // -----------------------------------------------------------------
            // 3. Configure SVG rendering options.
            //    - Set ImageType to SVG.
            //    - Enable FitToViewPort so the generated SVG contains a viewBox.
            // -----------------------------------------------------------------
            ImageOrPrintOptions svgOptions = new ImageOrPrintOptions
            {
                ImageType = ImageType.Svg,
                OnePagePerSheet = true,
                // The property is obsolete but still the reliable way to force the viewBox attribute.
                SVGFitToViewPort = true
            };

            // -----------------------------------------------------------------
            // 4. Export the chart to an SVG file.
            // -----------------------------------------------------------------
            string outputSvgPath = "ChartOutput.svg";
            try
            {
                chart.ToImage(outputSvgPath, svgOptions);
                Console.WriteLine($"Chart successfully exported to SVG: {outputSvgPath}");
            }
            catch (Exception ex)
            {
                Console.WriteLine($"Error during SVG export: {ex.Message}");
                return;
            }

            // -----------------------------------------------------------------
            // 5. Verify that the SVG contains a viewBox attribute.
            // -----------------------------------------------------------------
            try
            {
                if (File.Exists(outputSvgPath))
                {
                    string svgContent = File.ReadAllText(outputSvgPath);
                    bool hasViewBox = svgContent.Contains("viewBox=");
                    Console.WriteLine($"SVG contains viewBox attribute: {hasViewBox}");
                    if (!hasViewBox)
                    {
                        Console.WriteLine("Warning: viewBox attribute not found. The SVG may not scale responsively.");
                    }
                }
                else
                {
                    Console.WriteLine("SVG file was not created.");
                }
            }
            catch (Exception ex)
            {
                Console.WriteLine($"Error reading SVG file: {ex.Message}");
            }

            // -----------------------------------------------------------------
            // 6. Optional: display a short snippet of the SVG for manual inspection.
            // -----------------------------------------------------------------
            Console.WriteLine("\n--- SVG Header Preview ---");
            try
            {
                if (File.Exists(outputSvgPath))
                {
                    using (StreamReader reader = new StreamReader(outputSvgPath))
                    {
                        for (int i = 0; i < 5; i++)
                        {
                            string line = reader.ReadLine();
                            if (line == null) break;
                            Console.WriteLine(line);
                        }
                    }
                }
            }
            catch
            {
                // Ignore preview errors.
            }

            Console.WriteLine("\nProgram completed.");
        }
    }
}
