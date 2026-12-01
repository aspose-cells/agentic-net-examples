// Title: Generate a PDF/A‑1a compliant PDF from an Excel workbook using Aspose.Cells in C#
// Common Searches: how to save an Excel workbook as PDF/A-1a using Aspose.Cells C# | Aspose.Cells set PdfSaveOptions.Compliance to PdfA1a example | C# code to create archival PDF/A-1a from .xlsx with embedded fonts | export Excel to PDF/A-1a with one page per worksheet Aspose.Cells | convert workbook to PDF/A-1a compliance in .NET Core Aspose.Cells
// Tags: Aspose.Cells PDF/A-1a export | PdfSaveOptions compliance configuration | C# Excel to PDF/A-1a conversion | font embedding for PDF/A-1a compliance | single-page-per-sheet PDF generation

using System;
using System.IO;
using Aspose.Cells;
using Aspose.Cells.Rendering;

namespace PdfA1aExportDemo
{
    // The sample loads or creates an Excel workbook, configures PdfSaveOptions with PdfCompliance.PdfA1a, enables one-page-per-sheet and font embedding, and saves the workbook as a PDF/A‑1a file suitable for long‑term archival.
    class Program
    {
        static void Main(string[] args)
        {
            // Determine input and output file paths
            string inputPath = args.Length > 0 ? args[0] : "input.xlsx";
            string outputPath = args.Length > 1 ? args[1] : "output_PdfA1a.pdf";

            try
            {
                Workbook workbook;

                if (File.Exists(inputPath))
                {
                    // Load existing workbook
                    workbook = new Workbook(inputPath);
                    Console.WriteLine($"Loaded workbook from \"{inputPath}\".");
                }
                else
                {
                    // Create a simple workbook if the input file does not exist
                    workbook = new Workbook();
                    Worksheet sheet = workbook.Worksheets[0];
                    sheet.Name = "DemoSheet";

                    // Populate some sample data
                    sheet.Cells["A1"].PutValue("Aspose.Cells PDF/A‑1a Export Demo");
                    sheet.Cells["A2"].PutValue("Date:");
                    sheet.Cells["B2"].PutValue(DateTime.Now);
                    sheet.Cells["A3"].PutValue("Value:");
                    sheet.Cells["B3"].PutValue(12345.67);
                    sheet.Cells["A5"].PutValue("This PDF is generated with PDF/A‑1a compliance for archival purposes.");

                    // Apply a simple style
                    Style headerStyle = workbook.CreateStyle();
                    headerStyle.Font.IsBold = true;
                    headerStyle.Font.Size = 14;
                    sheet.Cells["A1"].SetStyle(headerStyle);

                    Console.WriteLine($"Created a new workbook because \"{inputPath}\" was not found.");
                }

                // Configure PDF save options for PDF/A‑1a compliance
                PdfSaveOptions pdfOptions = new PdfSaveOptions
                {
                    // Set the compliance level to PDF/A‑1a
                    Compliance = PdfCompliance.PdfA1a,

                    // Optional: one page per worksheet (makes the PDF easier to navigate)
                    OnePagePerSheet = true,

                    // Optional: embed all fonts (required for PDF/A‑1a, but set explicitly for clarity)
                    EmbedStandardWindowsFonts = true
                };

                // Save the workbook as PDF/A‑1a
                workbook.Save(outputPath, pdfOptions);
                Console.WriteLine($"PDF/A‑1a file successfully saved to \"{outputPath}\".");
            }
            catch (Exception ex)
            {
                // Output detailed error information
                Console.Error.WriteLine("An error occurred during PDF/A‑1a generation:");
                Console.Error.WriteLine(ex.Message);
                Console.Error.WriteLine(ex.StackTrace);
                Environment.Exit(1);
            }
        }
    }
}
