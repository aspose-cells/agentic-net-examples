using System;
using System.IO;
using Aspose.Cells;

namespace KeepOriginalNumberFormatHtmlExport
{
    class Program
    {
        static int Main(string[] args)
        {
            // Define input and output paths
            string inputPath = "input.xlsx";
            string outputPath = "output.html";

            try
            {
                // Ensure the Aspose.Cells license is set if you have one.
                // License license = new License();
                // license.SetLicense("Aspose.Cells.lic");

                Workbook workbook;

                if (File.Exists(inputPath))
                {
                    // Load existing workbook
                    workbook = new Workbook(inputPath);
                    Console.WriteLine($"Loaded workbook from \"{inputPath}\".");
                }
                else
                {
                    // Create a sample workbook with numeric data and custom formatting
                    workbook = new Workbook();
                    Worksheet sheet = workbook.Worksheets[0];
                    Cells cells = sheet.Cells;

                    // Populate some numeric values
                    cells["A1"].PutValue(1234.567);
                    cells["A2"].PutValue(0.1234);
                    cells["A3"].PutValue(987654321);

                    // Apply different number formats
                    Style style1 = workbook.CreateStyle();
                    style1.Number = 10; // "#,##0.00"
                    cells["A1"].SetStyle(style1);

                    Style style2 = workbook.CreateStyle();
                    style2.Number = 2; // "0.00%"
                    cells["A2"].SetStyle(style2);

                    Style style3 = workbook.CreateStyle();
                    style3.Number = 14; // "mm-dd-yy"
                    cells["A3"].PutValue(DateTime.Now);
                    cells["A3"].SetStyle(style3);

                    // Save the sample workbook for reference
                    workbook.Save(inputPath);
                    Console.WriteLine($"Sample workbook created and saved as \"{inputPath}\".");
                }

                // Configure HTML save options
                HtmlSaveOptions htmlOptions = new HtmlSaveOptions
                {
                    // Export only the first worksheet (adjust as needed)
                    ExportActiveWorksheetOnly = true,

                    // Export images as base64 to keep a single HTML file
                    ExportImagesAsBase64 = true

                    // The original numeric formatting is preserved by default.
                };

                // Perform the conversion
                workbook.Save(outputPath, htmlOptions);
                Console.WriteLine("Workbook successfully converted to HTML with original numeric formatting preserved.");
                Console.WriteLine($"HTML file saved at \"{Path.GetFullPath(outputPath)}\".");

                return 0;
            }
            catch (Exception ex)
            {
                Console.Error.WriteLine("An error occurred during the conversion process:");
                Console.Error.WriteLine(ex.Message);
                Console.Error.WriteLine(ex.StackTrace);
                return 1;
            }
        }
    }
}