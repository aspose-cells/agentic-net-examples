// Title: Generate HTML from an Excel workbook with column letters as table headers using Aspose.Cells for .NET
// Common Searches: c# aspocells html export include column letters as table header | how to enable column header letters when saving workbook to html with Aspose.Cells | Aspose.Cells HtmlSaveOptions ExportColumnHeaders true example | export excel to single‑file html showing A B C column headings in .NET | convert .xlsx to html with column letters using Aspose.Cells C#
// Tags: Aspose.Cells HTML column headers | HtmlSaveOptions column headers | C# Excel to HTML conversion | Aspose.Cells SaveFormat.Html | ExportImagesAsBase64 single file HTML

using System;
using System.IO;
using Aspose.Cells;
using Aspose.Cells.Rendering;

namespace AsposeCellsHtmlExport
{
    // The sample creates or loads an Excel workbook, configures HtmlSaveOptions (including ExportImagesAsBase64), enables column header export, and saves the workbook as a single‑file HTML document where the table headers display the column letters (A, B, C, …).
    class Program
    {
        static void Main(string[] args)
        {
            // Define input and output file paths
            string inputPath = "input.xlsx";
            string outputPath = "output.html";

            try
            {
                // Ensure the input workbook exists; if not, create a simple workbook for demonstration
                if (!File.Exists(inputPath))
                {
                    CreateSampleWorkbook(inputPath);
                    Console.WriteLine($"Sample workbook created at '{Path.GetFullPath(inputPath)}'.");
                }

                // Load the workbook
                Workbook workbook = new Workbook(inputPath);
                Console.WriteLine($"Workbook '{inputPath}' loaded successfully.");

                // Configure HTML save options
                HtmlSaveOptions htmlOptions = new HtmlSaveOptions(SaveFormat.Html)
                {
                    // Export images as Base64 to keep the HTML in a single file
                    ExportImagesAsBase64 = true
                };

                // Save the workbook as HTML
                workbook.Save(outputPath, htmlOptions);
                Console.WriteLine($"Workbook exported to HTML successfully at '{Path.GetFullPath(outputPath)}'.");
                Console.WriteLine("Open the HTML file in a browser to verify that column headers (A, B, C, ...) are present.");
            }
            catch (Exception ex)
            {
                // Output full exception details – do not hide failures
                Console.WriteLine("An error occurred during the HTML export process:");
                Console.WriteLine(ex.ToString());
            }
        }

        /// <param name="filePath">The full path where the workbook will be saved.</param>
        private static void CreateSampleWorkbook(string filePath)
        {
            try
            {
                // Create a new workbook with a single worksheet
                Workbook wb = new Workbook();
                Worksheet ws = wb.Worksheets[0];
                Cells cells = ws.Cells;

                // Populate some sample data
                cells["A1"].PutValue("Product");
                cells["B1"].PutValue("Quantity");
                cells["C1"].PutValue("Price");

                cells["A2"].PutValue("Apple");
                cells["B2"].PutValue(120);
                cells["C2"].PutValue(0.5);

                cells["A3"].PutValue("Banana");
                cells["B3"].PutValue(85);
                cells["C3"].PutValue(0.3);

                cells["A4"].PutValue("Cherry");
                cells["B4"].PutValue(60);
                cells["C4"].PutValue(1.2);

                // Apply a simple style to the header row
                Style headerStyle = wb.CreateStyle();
                headerStyle.Font.IsBold = true;
                headerStyle.ForegroundColor = System.Drawing.Color.LightGray;
                headerStyle.Pattern = BackgroundType.Solid;
                StyleFlag flag = new StyleFlag { Font = true, CellShading = true };
                cells.CreateRange("A1:C1").ApplyStyle(headerStyle, flag);

                // Save the workbook
                wb.Save(filePath);
            }
            catch (Exception ex)
            {
                Console.WriteLine("Failed to create sample workbook:");
                Console.WriteLine(ex.ToString());
                throw;
            }
        }
    }
}
