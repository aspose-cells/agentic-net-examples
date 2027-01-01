// Title: Export an Excel chart to a high‑resolution JPEG with a custom branding background color using Aspose.Cells for .NET
// Common Searches: Aspose.Cells C# export chart to JPEG with custom background color | How to set chart area background color before saving as image in Aspose.Cells | C# generate high DPI JPEG from Excel chart using Aspose.Cells | Apply branding color to Excel chart and convert to image with Aspose.Cells | Save first worksheet chart as JPEG with 300 DPI in .NET
// Tags: Aspose.Cells chart to JPEG conversion | set chart area background color Aspose.Cells | custom branding color Excel chart image | high DPI chart image Aspose.Cells | C# export Excel chart as JPEG

using System;
using System.Drawing;
using System.IO;
using Aspose.Cells;
using Aspose.Cells.Charts;
using Aspose.Cells.Drawing;
using Aspose.Cells.Rendering;

namespace ChartToJpegWithBranding
{
    // The example loads an Excel workbook (or creates a sample one), obtains the first chart or adds a column chart, applies a deep‑blue branding color to the chart and plot areas, configures JPEG options with 300 DPI resolution, ensures the output folder exists, saves the chart as a JPEG file, and optionally saves the modified workbook.
    class Program
    {
        static void Main(string[] args)
        {
            // Expected arguments:
            // args[0] - path to the source workbook (optional)
            // args[1] - path to the output JPEG file (optional)
            string sourcePath = args.Length > 0 ? args[0] : "input.xlsx";
            string outputPath = args.Length > 1 ? args[1] : "chart_output.jpg";

            Workbook workbook = null;
            try
            {
                if (File.Exists(sourcePath))
                {
                    Console.WriteLine($"Loading workbook from \"{sourcePath}\"...");
                    workbook = new Workbook(sourcePath);
                }
                else
                {
                    Console.WriteLine($"Source workbook \"{sourcePath}\" not found. Creating a sample workbook.");
                    workbook = CreateSampleWorkbook();
                }
            }
            catch (Exception ex)
            {
                Console.WriteLine($"Failed to load or create workbook: {ex.Message}");
                return;
            }

            // Get the first worksheet
            Worksheet sheet = workbook.Worksheets[0];

            // Ensure there is at least one chart; if not, create one
            Chart chart;
            if (sheet.Charts.Count > 0)
            {
                chart = sheet.Charts[0];
                Console.WriteLine("Using the first existing chart in the worksheet.");
            }
            else
            {
                Console.WriteLine("No chart found in the worksheet. Adding a sample column chart.");
                int chartIndex = sheet.Charts.Add(ChartType.Column, 5, 0, 20, 8);
                chart = sheet.Charts[chartIndex];
                chart.NSeries.Add("B2:B5", true);
                chart.NSeries.CategoryData = "A2:A5";
            }

            // Apply branding background color to the chart area and plot area
            // Example branding color: a deep blue (RGB 0,120,215)
            Color brandingColor = Color.FromArgb(0, 120, 215);
            try
            {
                chart.ChartArea.Area.ForegroundColor = brandingColor;
                chart.PlotArea.Area.ForegroundColor = brandingColor;
                Console.WriteLine($"Applied branding background color (RGB {brandingColor.R},{brandingColor.G},{brandingColor.B}) to chart.");
            }
            catch (Exception ex)
            {
                Console.WriteLine($"Failed to set chart background color: {ex.Message}");
                // Continue – background color is not critical for image generation
            }

            // Prepare image options for JPEG output
            ImageOrPrintOptions imgOptions = new ImageOrPrintOptions
            {
                ImageType = ImageType.Jpeg,
                HorizontalResolution = 300, // DPI
                VerticalResolution = 300    // DPI
            };

            // Ensure the output directory exists
            try
            {
                string outputDir = Path.GetDirectoryName(outputPath);
                if (!string.IsNullOrEmpty(outputDir) && !Directory.Exists(outputDir))
                {
                    Directory.CreateDirectory(outputDir);
                }
            }
            catch (Exception ex)
            {
                Console.WriteLine($"Failed to prepare output directory: {ex.Message}");
                return;
            }

            // Convert chart to JPEG
            try
            {
                Console.WriteLine($"Saving chart as JPEG to \"{outputPath}\"...");
                chart.ToImage(outputPath, imgOptions);
                Console.WriteLine("Chart image saved successfully.");
            }
            catch (Exception ex)
            {
                Console.WriteLine($"Error while converting chart to JPEG: {ex.Message}");
                return;
            }

            // Optionally, save the workbook (with the branding changes) for reference
            string workbookSavePath = Path.Combine(Path.GetDirectoryName(outputPath) ?? "", "workbook_with_branding.xlsx");
            try
            {
                workbook.Save(workbookSavePath);
                Console.WriteLine($"Workbook (with branding) saved to \"{workbookSavePath}\".");
            }
            catch (Exception ex)
            {
                Console.WriteLine($"Failed to save workbook: {ex.Message}");
            }
        }

        /// <returns>A Workbook instance containing sample data and a chart.</returns>
        private static Workbook CreateSampleWorkbook()
        {
            Workbook wb = new Workbook();
            Worksheet ws = wb.Worksheets[0];

            // Sample data
            ws.Cells["A1"].PutValue("Category");
            ws.Cells["A2"].PutValue("Q1");
            ws.Cells["A3"].PutValue("Q2");
            ws.Cells["A4"].PutValue("Q3");
            ws.Cells["A5"].PutValue("Q4");

            ws.Cells["B1"].PutValue("Revenue");
            ws.Cells["B2"].PutValue(15000);
            ws.Cells["B3"].PutValue(20000);
            ws.Cells["B4"].PutValue(18000);
            ws.Cells["B5"].PutValue(22000);

            // Add a column chart
            int chartIdx = ws.Charts.Add(ChartType.Column, 7, 0, 22, 12);
            Chart ch = ws.Charts[chartIdx];
            ch.NSeries.Add("B2:B5", true);
            ch.NSeries.CategoryData = "A2:A5";
            ch.Title.Text = "Quarterly Revenue";

            return wb;
        }
    }
}
