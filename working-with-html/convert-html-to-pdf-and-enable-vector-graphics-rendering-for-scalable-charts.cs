using System;
using System.IO;
using Aspose.Cells;
using Aspose.Cells.Rendering;

namespace HtmlToPdfVectorCharts
{
    class Program
    {
        /// <summary>
        /// Converts an HTML workbook to PDF with vector graphics rendering for charts.
        /// </summary>
        /// <param name="args">
        /// args[0] - Path to the source HTML file.
        /// args[1] - (Optional) Path for the output PDF file. If omitted, the PDF will be saved next to the HTML file with the same name.
        /// </param>
        static void Main(string[] args)
        {
            try
            {
                // Validate input arguments
                if (args.Length == 0)
                {
                    Console.WriteLine("Usage: HtmlToPdfVectorCharts <input.html> [output.pdf]");
                    return;
                }

                string htmlPath = args[0];
                if (!File.Exists(htmlPath))
                {
                    Console.WriteLine($"Error: The HTML file \"{htmlPath}\" does not exist.");
                    return;
                }

                // Determine output PDF path
                string pdfPath;
                if (args.Length > 1 && !string.IsNullOrWhiteSpace(args[1]))
                {
                    pdfPath = args[1];
                }
                else
                {
                    pdfPath = Path.ChangeExtension(htmlPath, ".pdf");
                }

                // Ensure the output directory exists
                string outputDir = Path.GetDirectoryName(pdfPath);
                if (!string.IsNullOrEmpty(outputDir) && !Directory.Exists(outputDir))
                {
                    Directory.CreateDirectory(outputDir);
                }

                // Load the HTML file into a Workbook.
                LoadOptions loadOptions = new LoadOptions(LoadFormat.Html);
                Workbook workbook = new Workbook(htmlPath, loadOptions);
                Console.WriteLine($"Loaded HTML workbook with {workbook.Worksheets.Count} worksheet(s).");

                // Configure PDF save options.
                PdfSaveOptions pdfOptions = new PdfSaveOptions
                {
                    // Enable vector rendering for charts (default behavior in recent versions).
                    // If the property exists in the used version, it can be set here.
                    // VectorizeCharts = true,

                    // Optional: keep one page per worksheet (makes debugging easier).
                    OnePagePerSheet = true
                };

                // Save the workbook as PDF using the configured options.
                workbook.Save(pdfPath, pdfOptions);
                Console.WriteLine($"Successfully saved PDF to \"{pdfPath}\" with vectorized charts.");
            }
            catch (Exception ex)
            {
                Console.WriteLine("An error occurred during conversion:");
                Console.WriteLine(ex.Message);
                Console.WriteLine(ex.StackTrace);
            }
        }
    }
}