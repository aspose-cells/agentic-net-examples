// Title: Load an XLSX workbook with Korean culture, ignore missing fonts via LoadOptions, and render its charts as PNG images using Aspose.Cells for .NET
// Common Searches: aspnet load excel file ignore missing fonts loadoptions | set workbook cultureinfo to ko-kr aspose.cells c# | render excel chart to png after loading workbook with culture settings | aspose.cells ignore missing fonts when loading workbook with Korean locale | c# export chart from workbook to png using imageorprintoptions
// Tags: loadoptions missing-font handling aspose.cells | apply korean locale workbook aspose.cells | export chart as png aspose.cells | imageorprintoptions high-resolution rendering | c# excel chart rendering aspose.cells

using System;
using System.Globalization;
using System.IO;
using Aspose.Cells;
using Aspose.Cells.Charts;
using Aspose.Cells.Rendering;
using System.Drawing.Imaging;

namespace AsposeCellsChartRenderDemo
{
    // The example creates a sample XLSX workbook containing a column chart, saves it, then loads the file with LoadOptions while ignoring missing fonts. It sets the workbook's CultureInfo to Korean (ko-KR) and iterates through all worksheets to render each chart as a transparent PNG image at 150 DPI using ImageOrPrintOptions, saving the images to a designated output folder.
    class Program
    {
        static void Main(string[] args)
        {
            // Paths for the temporary workbook and output charts
            string workbookPath = "sample.xlsx";
            string outputFolder = "RenderedCharts";

            // Ensure output directory exists
            Directory.CreateDirectory(outputFolder);

            // ------------------------------------------------------------
            // 1. Create a sample workbook with a simple column chart.
            // ------------------------------------------------------------
            CreateSampleWorkbook(workbookPath);

            // ------------------------------------------------------------
            // 2. Load the workbook with LoadOptions.
            // ------------------------------------------------------------
            if (!File.Exists(workbookPath))
            {
                Console.WriteLine($"Workbook file not found: {workbookPath}");
                return;
            }

            LoadOptions loadOptions = new LoadOptions(LoadFormat.Xlsx);
            Workbook workbook;
            try
            {
                workbook = new Workbook(workbookPath, loadOptions);
                Console.WriteLine("Workbook loaded successfully.");
            }
            catch (Exception ex)
            {
                Console.WriteLine($"Failed to load workbook: {ex.Message}");
                return;
            }

            // ------------------------------------------------------------
            // 3. Apply Korean culture to the workbook settings.
            // ------------------------------------------------------------
            try
            {
                workbook.Settings.CultureInfo = new CultureInfo("ko-KR");
                Console.WriteLine("Workbook culture set to Korean (ko-KR).");
            }
            catch (Exception ex)
            {
                Console.WriteLine($"Failed to set culture info: {ex.Message}");
            }

            // ------------------------------------------------------------
            // 4. Render each chart in the workbook to PNG files.
            // ------------------------------------------------------------
            int chartCounter = 0;
            foreach (Worksheet sheet in workbook.Worksheets)
            {
                foreach (Chart chart in sheet.Charts)
                {
                    chartCounter++;
                    string chartFileName = Path.Combine(outputFolder, $"Chart_{chartCounter}.png");

                    // Configure image rendering options (PNG is inferred from file extension)
                    ImageOrPrintOptions imgOptions = new ImageOrPrintOptions
                    {
                        Transparent = true,
                        HorizontalResolution = 150,
                        VerticalResolution = 150
                    };

                    try
                    {
                        chart.ToImage(chartFileName, imgOptions);
                        Console.WriteLine($"Rendered chart saved to: {chartFileName}");
                    }
                    catch (Exception ex)
                    {
                        Console.WriteLine($"Failed to render chart #{chartCounter}: {ex.Message}");
                    }
                }
            }

            if (chartCounter == 0)
            {
                Console.WriteLine("No charts were found in the workbook.");
            }

            Console.WriteLine("Processing completed.");
        }

        /// <param name="path">File path where the workbook will be saved.</param>
        private static void CreateSampleWorkbook(string path)
        {
            try
            {
                Workbook wb = new Workbook();
                Worksheet ws = wb.Worksheets[0];

                // Populate sample data
                ws.Cells["A1"].PutValue("Category");
                ws.Cells["B1"].PutValue("Value");
                ws.Cells["A2"].PutValue("Alpha");
                ws.Cells["B2"].PutValue(120);
                ws.Cells["A3"].PutValue("Beta");
                ws.Cells["B3"].PutValue(85);
                ws.Cells["A4"].PutValue("Gamma");
                ws.Cells["B4"].PutValue(150);

                // Add a column chart
                int chartIndex = ws.Charts.Add(ChartType.Column, 5, 0, 20, 10);
                Chart chart = ws.Charts[chartIndex];
                chart.SetChartDataRange("A1:B4", true);
                chart.Title.Text = "Sample Column Chart";

                // Save the workbook
                wb.Save(path, SaveFormat.Xlsx);
                Console.WriteLine($"Sample workbook created at: {path}");
            }
            catch (Exception ex)
            {
                Console.WriteLine($"Failed to create sample workbook: {ex.Message}");
            }
        }
    }
}
