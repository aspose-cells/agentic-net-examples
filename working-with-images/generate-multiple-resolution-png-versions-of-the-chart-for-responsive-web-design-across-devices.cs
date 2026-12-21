// Title: Generate multiple DPI PNG images of an Excel chart using Aspose.Cells for .NET
// Common Searches: how to render an Excel chart to PNG at different DPI values using Aspose.Cells C# | Aspose.Cells C# export chart as high‑resolution PNG for responsive web design | create 72 150 300 DPI chart images from a workbook with Aspose.Cells | C# code to save an Excel chart as PNG with custom horizontal and vertical resolution | generate multiple resolution PNG files from a single chart using ImageOrPrintOptions Aspose.Cells
// Tags: chart to PNG with custom DPI Aspose.Cells | ImageOrPrintOptions DPI rendering C# | export Excel chart as responsive PNG | multiple resolution chart images Aspose.Cells | C# generate chart PNG files per DPI

using System;
using System.IO;
using Aspose.Cells;
using Aspose.Cells.Charts;
using Aspose.Cells.Rendering;

namespace AsposeCellsChartExport
{
    // The example loads an existing workbook (or creates a sample one) containing a column chart, then iterates through DPI settings (72, 150, 300) using ImageOrPrintOptions to render the chart to PNG files at each resolution, storing the images in a designated output folder.
    class Program
    {
        static void Main(string[] args)
        {
            try
            {
                // Path to the source Excel file that contains the chart.
                // If the file does not exist, we will create a workbook with a sample chart.
                string sourceExcelPath = "ChartSource.xlsx";

                Workbook workbook;
                Worksheet sheet;
                Chart chart;

                if (File.Exists(sourceExcelPath))
                {
                    // Load existing workbook
                    workbook = new Workbook(sourceExcelPath);
                    sheet = workbook.Worksheets[0];

                    // Assume the first chart on the sheet is the one we want.
                    if (sheet.Charts.Count == 0)
                    {
                        Console.WriteLine($"No charts found in '{sourceExcelPath}'. Creating a sample chart instead.");
                        chart = CreateSampleChart(workbook, sheet);
                    }
                    else
                    {
                        chart = sheet.Charts[0];
                    }
                }
                else
                {
                    // Create a new workbook with sample data and a chart.
                    workbook = new Workbook();
                    sheet = workbook.Worksheets[0];
                    chart = CreateSampleChart(workbook, sheet);

                    // Save the workbook so the user can see the source file.
                    workbook.Save(sourceExcelPath, SaveFormat.Xlsx);
                    Console.WriteLine($"Sample workbook created at '{sourceExcelPath}'.");
                }

                // Define the desired DPI values for responsive images.
                int[] dpiValues = new int[] { 72, 150, 300 };

                // Output directory for generated PNG files.
                string outputDir = "ChartImages";
                Directory.CreateDirectory(outputDir);

                foreach (int dpi in dpiValues)
                {
                    // Configure image rendering options.
                    ImageOrPrintOptions imgOptions = new ImageOrPrintOptions
                    {
                        ImageType = Aspose.Cells.Drawing.ImageType.Png,
                        HorizontalResolution = dpi,
                        VerticalResolution = dpi,
                        // Ensure the whole chart fits into the image.
                        OnePagePerSheet = true
                    };

                    // Build output file name.
                    string outputFile = Path.Combine(outputDir, $"Chart_{dpi}dpi.png");

                    // Render the chart to PNG using the specified options.
                    chart.ToImage(outputFile, imgOptions);

                    Console.WriteLine($"Chart rendered at {dpi} DPI to '{outputFile}'.");
                }

                Console.WriteLine("All chart images have been generated successfully.");
            }
            catch (Exception ex)
            {
                Console.WriteLine($"Error: {ex.Message}");
                Console.WriteLine(ex.StackTrace);
            }
        }

        /// <param name="workbook">The workbook to which the worksheet belongs.</param>
        /// <param name="sheet">The worksheet where data and chart will be placed.</param>
        /// <returns>The created Chart object.</returns>
        private static Chart CreateSampleChart(Workbook workbook, Worksheet sheet)
        {
            // Populate sample data.
            sheet.Cells["A1"].PutValue("Category");
            sheet.Cells["B1"].PutValue("Value");
            sheet.Cells["A2"].PutValue("Alpha");
            sheet.Cells["B2"].PutValue(120);
            sheet.Cells["A3"].PutValue("Beta");
            sheet.Cells["B3"].PutValue(80);
            sheet.Cells["A4"].PutValue("Gamma");
            sheet.Cells["B4"].PutValue(150);
            sheet.Cells["A5"].PutValue("Delta");
            sheet.Cells["B5"].PutValue(60);

            // Add a column chart.
            int chartIndex = sheet.Charts.Add(ChartType.Column, 7, 0, 25, 10);
            Chart chart = sheet.Charts[chartIndex];

            // Set the data range for the chart.
            chart.NSeries.Add("B2:B5", true);
            chart.NSeries.CategoryData = "A2:A5";

            // Optional chart formatting.
            chart.Title.Text = "Sample Sales Data";
            chart.ShowLegend = true;
            chart.Legend.Position = LegendPositionType.Bottom;

            // Recalculate formulas (if any) and ensure the chart reflects the data.
            workbook.CalculateFormula();

            return chart;
        }
    }
}
