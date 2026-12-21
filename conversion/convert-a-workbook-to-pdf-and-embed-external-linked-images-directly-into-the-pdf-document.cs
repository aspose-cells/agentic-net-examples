// Title: How to convert an Excel workbook to PDF while embedding linked images using Aspose.Cells for .NET (C#)
// Common Searches: Aspose.Cells C# convert Excel to PDF embed external linked images | C# save workbook as PDF with linked pictures embedded using Aspose.Cells | How to ensure linked images are included when converting Excel to PDF with Aspose.Cells | Embedding external images in PDF output from Aspose.Cells workbook conversion | Aspose.Cells PDFSaveOptions default embed images linked in Excel file
// Tags: Aspose.Cells PDFSaveOptions image embedding | Excel workbook to PDF with external picture inclusion | C# Aspose.Cells export workbook as PDF with images | Embedding linked pictures during PDF conversion with Aspose.Cells | Default image handling in Aspose.Cells PDF export

using System;
using System.IO;
using Aspose.Cells;
using Aspose.Cells.Rendering;

namespace WorkbookToPdfWithEmbeddedImages
{
    // The C# program validates input arguments, loads an Excel workbook, configures PdfSaveOptions (using defaults that embed linked images), and saves the workbook as a PDF, ensuring any externally linked pictures are embedded directly in the resulting PDF file.
    class Program
    {
        static void Main(string[] args)
        {
            try
            {
                // Validate arguments
                if (args.Length != 2)
                {
                    Console.WriteLine("Incorrect number of arguments.");
                    Console.WriteLine("Usage: WorkbookToPdfWithEmbeddedImages.exe <inputWorkbookPath> <outputPdfPath>");
                    return;
                }

                string inputPath = args[0];
                string outputPath = args[1];

                // Verify input workbook exists
                if (!File.Exists(inputPath))
                {
                    Console.WriteLine($"Input workbook not found: {inputPath}");
                    return;
                }

                // Ensure output directory exists
                string outputDir = Path.GetDirectoryName(Path.GetFullPath(outputPath));
                if (!string.IsNullOrEmpty(outputDir) && !Directory.Exists(outputDir))
                {
                    Directory.CreateDirectory(outputDir);
                }

                // Load the workbook
                Workbook workbook;
                try
                {
                    workbook = new Workbook(inputPath);
                }
                catch (Exception ex)
                {
                    Console.WriteLine($"Failed to load workbook: {ex.Message}");
                    return;
                }

                // Save workbook as PDF (images are embedded by default)
                try
                {
                    PdfSaveOptions pdfOptions = new PdfSaveOptions
                    {
                        // Optional settings can be configured here, e.g.:
                        // Compliance = PdfCompliance.PdfA1b,
                        // ImageResolution = 300
                    };

                    workbook.Save(outputPath, pdfOptions);
                }
                catch (Exception ex)
                {
                    Console.WriteLine($"Failed to save PDF: {ex.Message}");
                    return;
                }

                Console.WriteLine("Workbook successfully converted to PDF with embedded images:");
                Console.WriteLine($"  Input : {Path.GetFullPath(inputPath)}");
                Console.WriteLine($"  Output: {Path.GetFullPath(outputPath)}");
            }
            catch (Exception ex)
            {
                Console.WriteLine("An unexpected error occurred:");
                Console.WriteLine(ex.Message);
                Console.WriteLine(ex.StackTrace);
            }
        }
    }
}
