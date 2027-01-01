// Title: Save an Excel workbook as HTML directly to a MemoryStream using Aspose.Cells for .NET
// Common Searches: how to export an Excel file to HTML in memory with Aspose.Cells C# | Aspose.Cells save workbook to MemoryStream instead of file | C# convert XLSX to HTML string using Aspose.Cells | embed images as Base64 when exporting Excel to HTML with Aspose.Cells | read HTML output from Aspose.Cells MemoryStream for further processing
// Tags: Aspose.Cells HTML export to MemoryStream | C# Excel to HTML conversion in memory | embed images as Base64 Aspose.Cells HTMLSaveOptions | save workbook as HTML without physical file | process HTML stream from Aspose.Cells

using System;
using System.IO;
using Aspose.Cells;

namespace AsposeCellsHtmlToMemoryStream
{
    // The example loads an Excel workbook (creating a sample if missing), configures HtmlSaveOptions to embed images as Base64 and avoid separate CSS, then saves the workbook as HTML directly into a MemoryStream. After resetting the stream position, it reads the HTML string for preview and reports the stream length, enabling further in‑memory processing such as network transmission or database storage.
    class Program
    {
        static void Main(string[] args)
        {
            try
            {
                // Path to the source Excel file. Adjust as needed.
                string inputPath = "Sample.xlsx";

                // Ensure the input workbook exists; if not, create a simple one.
                if (!File.Exists(inputPath))
                {
                    CreateSampleWorkbook(inputPath);
                    Console.WriteLine($"Created sample workbook at '{inputPath}'.");
                }

                // Load the workbook from the file.
                Workbook workbook = new Workbook(inputPath);
                Console.WriteLine($"Loaded workbook with {workbook.Worksheets.Count} worksheet(s).");

                // Prepare HTML save options (optional customizations can be added here).
                HtmlSaveOptions htmlOptions = new HtmlSaveOptions
                {
                    // Example: embed images as Base64 to keep everything in the single HTML stream.
                    ExportImagesAsBase64 = true,
                    // Example: do not export separate CSS files.
                    ExportWorksheetCSSSeparately = false,
                    // Example: export grid lines.
                    ExportGridLines = true
                };

                // Save the workbook to a MemoryStream as HTML.
                using (MemoryStream htmlStream = new MemoryStream())
                {
                    // The overload that accepts a Stream and SaveOptions.
                    workbook.Save(htmlStream, htmlOptions);

                    // Reset the stream position to the beginning before reading.
                    htmlStream.Position = 0;

                    // Convert the HTML bytes to a string (assuming UTF-8 encoding).
                    string htmlContent;
                    using (StreamReader reader = new StreamReader(htmlStream))
                    {
                        htmlContent = reader.ReadToEnd();
                    }

                    // Output a preview of the generated HTML.
                    Console.WriteLine("=== HTML Output Preview (first 500 characters) ===");
                    Console.WriteLine(htmlContent.Length > 500
                        ? htmlContent.Substring(0, 500) + "..."
                        : htmlContent);
                    Console.WriteLine("=== End of Preview ===");

                    // The MemoryStream can now be used for further in‑memory processing,
                    // such as sending over a network, storing in a database, etc.
                    // Example: write the stream length.
                    Console.WriteLine($"HTML stream length: {htmlStream.Length} bytes");
                }
            }
            catch (Exception ex)
            {
                // Report any unexpected errors.
                Console.Error.WriteLine("An error occurred:");
                Console.Error.WriteLine(ex.Message);
                Console.Error.WriteLine(ex.StackTrace);
            }
        }

        /// <param name="path">File path where the workbook will be saved.</param>
        private static void CreateSampleWorkbook(string path)
        {
            Workbook wb = new Workbook();
            Worksheet ws = wb.Worksheets[0];

            // Populate some sample data.
            ws.Cells["A1"].PutValue("Product");
            ws.Cells["B1"].PutValue("Price");
            ws.Cells["A2"].PutValue("Apple");
            ws.Cells["B2"].PutValue(1.25);
            ws.Cells["A3"].PutValue("Banana");
            ws.Cells["B3"].PutValue(0.80);
            ws.Cells["A4"].PutValue("Total");
            ws.Cells["B4"].Formula = "=SUM(B2:B3)";

            // Calculate formulas so that the total is evaluated.
            wb.CalculateFormula();

            // Save as XLSX.
            wb.Save(path, SaveFormat.Xlsx);
        }
    }
}
