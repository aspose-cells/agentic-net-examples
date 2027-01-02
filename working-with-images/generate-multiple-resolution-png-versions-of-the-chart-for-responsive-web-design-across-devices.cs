using System;
using System.IO;
using Aspose.Cells;
using Aspose.Cells.Charts;
using Aspose.Cells.Rendering;

namespace AsposeCellsChartResponsiveExport
{
    class Program
    {
        /// <summary>
        /// Entry point. Generates PNG images of a chart at multiple DPI resolutions.
        /// Usage:
        ///   AsposeCellsChartResponsiveExport.exe <excelFilePath> [outputDirectory]
        /// If the Excel file does not exist, a sample workbook with a chart will be created.
        /// </summary>
        static void Main(string[] args)
        {
            try
            {
                if (args.Length < 1)
                {
                    Console.WriteLine("Usage: AsposeCellsChartResponsiveExport.exe <excelFilePath> [outputDirectory]");
                    return;
                }

                string excelPath = args[0];
                string outputDir = args.Length >= 2 ? args[1] : Path.Combine(Directory.GetCurrentDirectory(), "ChartImages");

                // Ensure output directory exists
                Directory.CreateDirectory(outputDir);

                // Load or create workbook
                Workbook workbook;
                if (File.Exists(excelPath))
                {
                    Console.WriteLine($"Loading workbook from \"{excelPath}\"...");
                    workbook = new Workbook(excelPath);
                }
                else
                {
                    Console.WriteLine($"File \"{excelPath}\" not found. Creating a sample workbook with a chart.");
                    workbook = CreateSampleWorkbookWithChart(out int chartIndex);
                    // Save the sample workbook for reference
                    workbook.Save(excelPath, SaveFormat.Xlsx);
                    Console.WriteLine($"Sample workbook saved to \"{excelPath}\".");
                }

                // Retrieve the first worksheet
                Worksheet sheet = workbook.Worksheets[0];

                // Find a chart to export
                Chart chart = null;
                if (sheet.Charts.Count > 0)
                {
                    chart = sheet.Charts[0];
                    Console.WriteLine($"Using existing chart \"{chart.Name}\" on worksheet \"{sheet.Name}\".");
                }
                else
                {
                    Console.WriteLine("No chart found in the workbook. Creating a default chart.");
                    int chartIdx = sheet.Charts.Add(ChartType.Column, 5, 0, 15, 5);
                    chart = sheet.Charts[chartIdx];
                    // Populate minimal data for the chart
                    sheet.Cells["A1"].PutValue("Category");
                    sheet.Cells["B1"].PutValue("Value");
                    sheet.Cells["A2"].PutValue("A");
                    sheet.Cells["B2"].PutValue(10);
                    sheet.Cells["A3"].PutValue("B");
                    sheet.Cells["B3"].PutValue(20);
                    chart.NSeries.Add("B2:B3", true);
                    chart.NSeries.CategoryData = "A2:A3";
                    chart.Title.Text = "Sample Chart";
                }

                // Define desired DPI resolutions (standard web device pixel ratios)
                int[] dpiValues = new int[] { 96, 150, 300 }; // 1x, ~1.5x, 2x

                foreach (int dpi in dpiValues)
                {
                    // Configure image options
                    ImageOrPrintOptions imgOptions = new ImageOrPrintOptions
                    {
                        ImageType = Aspose.Cells.Drawing.ImageType.Png,
                        HorizontalResolution = dpi,
                        VerticalResolution = dpi,
                        // Ensure the whole chart fits on a single image
                        OnePagePerSheet = true
                    };

                    // Build output file name
                    string outputFile = Path.Combine(outputDir, $"Chart_{dpi}dpi.png");

                    // Export chart to PNG
                    Console.WriteLine($"Exporting chart at {dpi} DPI to \"{outputFile}\"...");
                    chart.ToImage(outputFile, imgOptions);
                }

                Console.WriteLine("All images have been generated successfully.");
            }
            catch (Exception ex)
            {
                Console.WriteLine($"Error: {ex.Message}");
                Console.WriteLine(ex.StackTrace);
            }
        }

        /// <summary>
        /// Creates a sample workbook containing a simple column chart.
        /// Returns the workbook and the index of the created chart.
        /// </summary>
        private static Workbook CreateSampleWorkbookWithChart(out int chartIndex)
        {
            Workbook wb = new Workbook();
            Worksheet ws = wb.Worksheets[0];

            // Populate sample data
            ws.Cells["A1"].PutValue("Category");
            ws.Cells["B1"].PutValue("Value");
            ws.Cells["A2"].PutValue("Apple");
            ws.Cells["B2"].PutValue(30);
            ws.Cells["A3"].PutValue("Banana");
            ws.Cells["B3"].PutValue(45);
            ws.Cells["A4"].PutValue("Cherry");
            ws.Cells["B4"].PutValue(25);

            // Add a column chart
            chartIndex = ws.Charts.Add(ChartType.Column, 5, 0, 20, 10);
            Chart chart = ws.Charts[chartIndex];
            chart.NSeries.Add("B2:B4", true);
            chart.NSeries.CategoryData = "A2:A4";
            chart.Title.Text = "Fruit Sales";
            chart.ShowLegend = true;

            return wb;
        }
    }
}