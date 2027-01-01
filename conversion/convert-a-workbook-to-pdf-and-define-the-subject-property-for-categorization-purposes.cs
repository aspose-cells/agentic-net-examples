// Title: Convert an Excel workbook to PDF and assign the Subject built‑in document property using Aspose.Cells for .NET
// Common Searches: how to set the built‑in Subject property in an Excel workbook before exporting to PDF with Aspose.Cells C# | Aspose.Cells example for converting .xlsx to PDF while adding custom document metadata in .NET | C# code to embed standard Windows fonts when saving an Excel file as PDF using Aspose.Cells | set PDF metadata from an Excel workbook using PdfSaveOptions in Aspose.Cells | save workbook as PDF and define Subject for categorization with Aspose.Cells .NET
// Tags: Aspose.Cells built‑in document property | Excel to PDF conversion with metadata | PdfSaveOptions embed standard fonts | Workbook.Save PDF example C# | define Subject property for PDF categorization

using System;
using System.IO;
using Aspose.Cells;

namespace WorkbookToPdfWithSubject
{
    // The sample loads an XLSX workbook with Aspose.Cells, assigns "Quarterly Sales Report" to the built‑in Subject property, configures PdfSaveOptions to embed standard Windows fonts, and saves the workbook as a PDF, handling missing files and output directory creation.
    class Program
    {
        static void Main(string[] args)
        {
            // Define input and output file paths
            string inputPath = Path.Combine(AppDomain.CurrentDomain.BaseDirectory, "input.xlsx");
            string outputPath = Path.Combine(AppDomain.CurrentDomain.BaseDirectory, "output.pdf");

            // Verify that the input file exists
            if (!File.Exists(inputPath))
            {
                Console.WriteLine($"Error: Input file not found at '{inputPath}'.");
                return;
            }

            // Ensure the output directory exists
            try
            {
                string outputDir = Path.GetDirectoryName(outputPath);
                if (!string.IsNullOrEmpty(outputDir) && !Directory.Exists(outputDir))
                {
                    Directory.CreateDirectory(outputDir);
                }
            }
            catch (Exception dirEx)
            {
                Console.WriteLine("Failed to create output directory:");
                Console.WriteLine(dirEx.Message);
                return;
            }

            try
            {
                // Load the workbook
                using (Workbook workbook = new Workbook(inputPath))
                {
                    // Set the built‑in Subject property for categorization
                    workbook.BuiltInDocumentProperties["Subject"].Value = "Quarterly Sales Report";

                    // Create PDF save options (customize as needed)
                    PdfSaveOptions pdfOptions = new PdfSaveOptions
                    {
                        // Example: embed standard Windows fonts
                        EmbedStandardWindowsFonts = true
                        // Example: set compliance to PDF/A‑1b (optional)
                        // Compliance = PdfCompliance.PdfA1b
                    };

                    // Save the workbook as PDF
                    workbook.Save(outputPath, pdfOptions);

                    Console.WriteLine("Workbook successfully converted to PDF.");
                    Console.WriteLine($"Output file: {outputPath}");
                }
            }
            catch (Exception ex)
            {
                Console.WriteLine("An error occurred during conversion:");
                Console.WriteLine(ex.Message);
            }
        }
    }
}
