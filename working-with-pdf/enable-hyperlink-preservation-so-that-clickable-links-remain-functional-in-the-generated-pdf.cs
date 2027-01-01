using System;
using System.IO;
using Aspose.Cells;
using Aspose.Cells.Rendering;

namespace HyperlinkPreservePdfDemo
{
    class Program
    {
        static void Main(string[] args)
        {
            // Paths for input Excel and output PDF
            string inputPath = "input.xlsx";
            string outputPath = "output.pdf";

            // Create a sample workbook with a hyperlink if the input file does not exist
            if (!File.Exists(inputPath))
            {
                CreateSampleWorkbookWithHyperlink(inputPath);
                Console.WriteLine($"Sample workbook created at '{inputPath}'.");
            }

            // Ensure the input file exists before attempting to load it
            if (!File.Exists(inputPath))
            {
                Console.WriteLine($"Error: Input file '{inputPath}' not found.");
                return;
            }

            try
            {
                // Load the workbook
                Workbook workbook = new Workbook(inputPath);

                // Configure PDF save options (hyperlinks are preserved by default)
                PdfSaveOptions pdfOptions = new PdfSaveOptions
                {
                    // Example: set one page per sheet if needed
                    // OnePagePerSheet = false
                };

                // Save the workbook as PDF with the configured options
                workbook.Save(outputPath, pdfOptions);
                Console.WriteLine($"PDF successfully saved to '{outputPath}' with hyperlinks preserved.");
            }
            catch (Exception ex)
            {
                Console.WriteLine("An error occurred while converting the workbook to PDF:");
                Console.WriteLine(ex.Message);
            }
        }

        /// <summary>
        /// Creates a simple workbook containing a hyperlink in cell A1.
        /// </summary>
        /// <param name="filePath">The full path where the workbook will be saved.</param>
        private static void CreateSampleWorkbookWithHyperlink(string filePath)
        {
            try
            {
                // Create a new workbook and get the first worksheet
                Workbook wb = new Workbook();
                Worksheet ws = wb.Worksheets[0];

                // Put display text in the cell
                ws.Cells["A1"].PutValue("Visit Aspose");

                // Add a hyperlink to the cell (A1)
                ws.Hyperlinks.Add(0, 0, 1, 1, "https://www.aspose.com");

                // Format the cell to look like a typical hyperlink
                Style linkStyle = wb.CreateStyle();
                linkStyle.Font.Color = System.Drawing.Color.Blue;
                linkStyle.Font.Underline = FontUnderlineType.Single;
                ws.Cells["A1"].SetStyle(linkStyle);

                // Save the workbook
                wb.Save(filePath);
            }
            catch (Exception ex)
            {
                Console.WriteLine("Failed to create sample workbook:");
                Console.WriteLine(ex.Message);
            }
        }
    }
}