using System;
using System.IO;
using Aspose.Cells;

namespace AsposeCellsHtmlExport
{
    class Program
    {
        static void Main(string[] args)
        {
            // Paths for input workbook and output HTML file
            string inputPath = "input.xlsx";
            string outputPath = "output.html";

            // Verify that the input file exists
            if (!File.Exists(inputPath))
            {
                Console.WriteLine($"Error: Input file \"{inputPath}\" not found.");
                return;
            }

            try
            {
                // Load the workbook from the specified file
                Workbook workbook = new Workbook(inputPath);

                // OPTIONAL: Adjust page margins for the first worksheet (values are in inches)
                Worksheet sheet = workbook.Worksheets[0];
                PageSetup pageSetup = sheet.PageSetup;
                pageSetup.LeftMargin = 0.5;
                pageSetup.RightMargin = 0.5;
                pageSetup.TopMargin = 0.5;
                pageSetup.BottomMargin = 0.5;

                // Configure HTML save options
                HtmlSaveOptions htmlOptions = new HtmlSaveOptions
                {
                    // Embed images directly into the HTML as Base64 strings
                    ExportImagesAsBase64 = true,

                    // Export all worksheets (set to true to export only the active sheet)
                    ExportActiveWorksheetOnly = false
                };

                // Save the workbook as an HTML file with the configured options
                workbook.Save(outputPath, htmlOptions);

                Console.WriteLine($"Workbook successfully exported to HTML with embedded images: \"{outputPath}\"");
            }
            catch (Exception ex)
            {
                Console.WriteLine("An error occurred during the export process:");
                Console.WriteLine(ex.Message);
            }
        }
    }
}