// Title: Convert an Excel workbook to HTML with all images embedded as Base64 data URIs using Aspose.Cells for .NET
// Common Searches: Aspose.Cells export Excel to HTML with embedded images as Base64 in C# | How to save a worksheet as HTML and embed charts as data URIs using Aspose.Cells | C# example for converting Excel to HTML with inline images using Aspose.Cells | Generate HTML from Excel with inline Base64 images using Aspose.Cells .NET | Export only the active worksheet to HTML with embedded pictures in Aspose.Cells
// Tags: Aspose.Cells HtmlSaveOptions ExportImagesAsBase64 | inline Base64 images in HTML export | active worksheet HTML conversion Aspose.Cells | C# Excel to HTML with embedded chart images | data URI image embedding Aspose.Cells

using System;
using System.IO;
using System.Drawing.Imaging;
using Aspose.Cells;
using Aspose.Cells.Charts;

namespace ExcelToHtmlBase64
{
    // The sample loads an Excel workbook (or creates one with a chart), configures HtmlSaveOptions to set ExportImagesAsBase64=true and ExportActiveWorksheetOnly=true, and saves the file as HTML where every image, including chart graphics, is embedded directly as a Base64 data URI.
    class Program
    {
        static void Main(string[] args)
        {
            try
            {
                // Determine input and output paths.
                // If an input file path is supplied as a command‑line argument, use it.
                // Otherwise, create a sample workbook programmatically.
                string outputHtmlPath = "output.html";

                Workbook workbook;

                if (args.Length > 0 && File.Exists(args[0]))
                {
                    string inputPath = args[0];
                    Console.WriteLine($"Loading workbook from \"{inputPath}\"...");
                    workbook = new Workbook(inputPath);
                }
                else
                {
                    Console.WriteLine("No valid input file supplied. Creating a sample workbook with a chart...");
                    workbook = CreateSampleWorkbook();
                }

                // Configure HTML save options to embed all images (including charts) as Base64 data URIs.
                HtmlSaveOptions htmlOptions = new HtmlSaveOptions(SaveFormat.Html)
                {
                    ExportImagesAsBase64 = true,
                    // Export only the first worksheet for simplicity.
                    ExportActiveWorksheetOnly = true
                };

                Console.WriteLine($"Saving workbook as HTML to \"{outputHtmlPath}\" with images embedded as Base64...");
                workbook.Save(outputHtmlPath, htmlOptions);

                Console.WriteLine("HTML export completed successfully.");
                Console.WriteLine($"Open \"{Path.GetFullPath(outputHtmlPath)}\" in a browser to view the result.");
            }
            catch (Exception ex)
            {
                Console.Error.WriteLine("An error occurred during the export process:");
                Console.Error.WriteLine(ex.Message);
                Console.Error.WriteLine(ex.StackTrace);
            }
        }

        /// <returns>A Workbook instance populated with data and a chart.</returns>
        private static Workbook CreateSampleWorkbook()
        {
            Workbook wb = new Workbook();
            Worksheet ws = wb.Worksheets[0];

            // Populate sample data.
            ws.Cells["A1"].PutValue("Month");
            ws.Cells["B1"].PutValue("Sales");

            string[] months = { "Jan", "Feb", "Mar", "Apr", "May" };
            int[] sales = { 120, 150, 180, 130, 170 };

            for (int i = 0; i < months.Length; i++)
            {
                ws.Cells[i + 2, 0].PutValue(months[i]);   // Column A
                ws.Cells[i + 2, 1].PutValue(sales[i]);   // Column B
            }

            // Add a column chart based on the data.
            int chartIndex = ws.Charts.Add(ChartType.Column, 7, 0, 25, 15);
            Chart chart = ws.Charts[chartIndex];
            chart.SetChartDataRange("A1:B6", true);
            chart.Title.Text = "Monthly Sales";

            // Adjust chart style (optional).
            chart.Style = 2;

            return wb;
        }
    }
}
