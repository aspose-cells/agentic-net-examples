// Title: Save an Excel workbook as HTML with high‑resolution PNG chart images using Aspose.Cells for .NET
// Common Searches: Aspose.Cells C# export chart to PNG when saving workbook as HTML | How to set chart image DPI to 300 in Aspose.Cells HtmlSaveOptions | Save Excel file to a single HTML file with embedded PNG charts using Aspose.Cells | Configure HtmlSaveOptions.ImageOptions for high‑resolution charts in .NET | Export Excel charts as Base64 PNG in HTML with Aspose.Cells
// Tags: htmlsaveoptions imageoptions png export | high resolution chart export aspose.cells | embed chart images base64 html aspose.cells | chart dpi configuration aspose.cells | c# export workbook to html with png charts

using System;
using System.IO;
using Aspose.Cells;
using Aspose.Cells.Charts;
using Aspose.Cells.Rendering;
using Aspose.Cells.Drawing;

namespace AsposeCellsHtmlExport
{
    // The example loads or creates an Excel workbook, sets HtmlSaveOptions to embed images as Base64, configures ImageOptions for PNG format with 300 dpi resolution, and saves the workbook as a single HTML file containing high‑resolution chart images.
    class Program
    {
        static void Main(string[] args)
        {
            // Paths for input and output files
            string sourcePath = "SampleInput.xlsx";
            string outputPath = "WorkbookWithHighResCharts.html";

            Workbook workbook = null;

            try
            {
                // Load existing workbook if it exists; otherwise create a sample one
                if (File.Exists(sourcePath))
                {
                    workbook = new Workbook(sourcePath);
                    Console.WriteLine($"Loaded workbook from \"{sourcePath}\".");
                }
                else
                {
                    workbook = CreateSampleWorkbook();
                    workbook.Save(sourcePath);
                    Console.WriteLine($"Created sample workbook and saved to \"{sourcePath}\".");
                }

                // Configure HTML save options
                HtmlSaveOptions htmlOptions = new HtmlSaveOptions
                {
                    // Export images (including charts) as Base64 to keep a single HTML file
                    ExportImagesAsBase64 = true
                };

                // Set image options for high‑resolution PNG output
                htmlOptions.ImageOptions.ImageType = ImageType.Png; // Use PNG for chart images
                htmlOptions.ImageOptions.HorizontalResolution = 300;
                htmlOptions.ImageOptions.VerticalResolution = 300;
                htmlOptions.ImageOptions.Quality = 100; // Not used for PNG but kept for completeness

                // Save the workbook as HTML
                workbook.Save(outputPath, htmlOptions);
                Console.WriteLine($"Workbook successfully saved as HTML with high‑resolution PNG charts to \"{outputPath}\".");
            }
            catch (Exception ex)
            {
                Console.WriteLine("An error occurred during processing:");
                Console.WriteLine(ex.Message);
                Console.WriteLine(ex.StackTrace);
            }
        }

        /// <returns>A populated Workbook instance.</returns>
        private static Workbook CreateSampleWorkbook()
        {
            Workbook wb = new Workbook();
            Worksheet ws = wb.Worksheets[0];

            // Populate sample data
            ws.Cells["A1"].PutValue("Category");
            ws.Cells["B1"].PutValue("Value");
            ws.Cells["A2"].PutValue("A");
            ws.Cells["B2"].PutValue(30);
            ws.Cells["A3"].PutValue("B");
            ws.Cells["B3"].PutValue(55);
            ws.Cells["A4"].PutValue("C");
            ws.Cells["B4"].PutValue(80);
            ws.Cells["A5"].PutValue("D");
            ws.Cells["B5"].PutValue(45);

            // Add a column chart
            int chartIndex = ws.Charts.Add(ChartType.Column, 7, 0, 20, 8);
            Chart chart = ws.Charts[chartIndex];
            chart.NSeries.Add("B2:B5", true);
            chart.NSeries.CategoryData = "A2:A5";
            chart.Title.Text = "Sample Column Chart";

            // Adjust page setup to ensure the chart fits nicely when rendered
            ws.PageSetup.FitToPagesWide = 1;
            ws.PageSetup.FitToPagesTall = 0;

            return wb;
        }
    }
}
