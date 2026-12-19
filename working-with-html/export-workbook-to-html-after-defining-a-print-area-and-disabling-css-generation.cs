// Title: Export an Excel workbook to HTML with a defined print area and inline styles using Aspose.Cells for C#
// Common Searches: how to export only the print area of an Excel worksheet to HTML with Aspose.Cells in C# | Aspose.Cells C# save workbook as HTML without generating a separate CSS file | embed worksheet images as Base64 when exporting to HTML using Aspose.Cells | set print area before exporting to HTML with Aspose.Cells example | disable external stylesheet generation in Aspose.Cells HtmlSaveOptions
// Tags: HtmlSaveOptions ExportPrintAreaOnly C# | Aspose.Cells disable external CSS HTML export | Aspose.Cells embed images Base64 HTML | set worksheet print area Aspose.Cells | export workbook to HTML Aspose.Cells C#

using System;
using System.IO;
using System.Reflection;
using Aspose.Cells;

namespace AsposeCellsHtmlExport
{
    // The example loads or creates a workbook, defines the worksheet's print area (A1:B4), configures HtmlSaveOptions to export only that area, disables separate CSS generation so styles are inlined, embeds images as Base64, and saves the result as an HTML file.
    class Program
    {
        static void Main(string[] args)
        {
            try
            {
                // Determine the folder where the executable resides – this will be used for input/output files.
                string exeFolder = Path.GetDirectoryName(Assembly.GetExecutingAssembly().Location);
                if (string.IsNullOrEmpty(exeFolder))
                {
                    exeFolder = Directory.GetCurrentDirectory();
                }

                // Input workbook (optional). If it does not exist we will create a simple workbook.
                string inputPath = Path.Combine(exeFolder, "input.xlsx");
                Workbook workbook;

                if (File.Exists(inputPath))
                {
                    Console.WriteLine($"Loading existing workbook from \"{inputPath}\".");
                    workbook = new Workbook(inputPath);
                }
                else
                {
                    Console.WriteLine("Input file not found – creating a sample workbook in memory.");
                    workbook = new Workbook();
                    Worksheet ws = workbook.Worksheets[0];
                    ws.Name = "SampleSheet";

                    // Populate some sample data.
                    ws.Cells["A1"].PutValue("Product");
                    ws.Cells["B1"].PutValue("Price");
                    ws.Cells["A2"].PutValue("Apple");
                    ws.Cells["B2"].PutValue(1.20);
                    ws.Cells["A3"].PutValue("Banana");
                    ws.Cells["B3"].PutValue(0.80);
                    ws.Cells["A4"].PutValue("Cherry");
                    ws.Cells["B4"].PutValue(2.50);
                }

                // ------------------------------------------------------------
                // 1. Define the print area that should be exported.
                // ------------------------------------------------------------
                Worksheet worksheet = workbook.Worksheets[0];
                worksheet.PageSetup.PrintArea = "A1:B4";
                Console.WriteLine($"Print area set to: {worksheet.PageSetup.PrintArea}");

                // ------------------------------------------------------------
                // 2. Configure HTML export options.
                //    - Export only the defined print area.
                //    - Disable generation of any CSS (styles will be inlined).
                //    - Keep images embedded as Base64 to avoid external files.
                // ------------------------------------------------------------
                HtmlSaveOptions htmlOptions = new HtmlSaveOptions
                {
                    // Export only the cells inside the print area.
                    ExportPrintAreaOnly = true,

                    // Ensure that no external CSS file is emitted.
                    ExportWorksheetCSSSeparately = false,

                    // Embed images directly into the HTML using Base64 encoding.
                    ExportImagesAsBase64 = true
                };

                // ------------------------------------------------------------
                // 3. Save the workbook as HTML.
                // ------------------------------------------------------------
                string outputPath = Path.Combine(exeFolder, "output.html");
                workbook.Save(outputPath, htmlOptions);
                Console.WriteLine($"Workbook successfully exported to HTML at \"{outputPath}\".");
            }
            catch (Exception ex)
            {
                Console.WriteLine("An error occurred during the export process:");
                Console.WriteLine(ex.Message);
                Console.WriteLine(ex.StackTrace);
            }
        }
    }
}
