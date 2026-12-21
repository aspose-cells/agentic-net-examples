// Title: Convert an Excel workbook with WordArt to PDF while preserving gradient fills using Aspose.Cells for .NET
// Common Searches: C# Aspose.Cells convert Excel file containing WordArt to PDF with gradient fill retention | how to keep WordArt gradient colors when saving .xlsx as PDF using Aspose.Cells | Aspose.Cells PDFSaveOptions settings for preserving WordArt visual fidelity in .NET | example code to enumerate WordArt shapes before exporting Excel to PDF with Aspose.Cells | convert each worksheet to a separate PDF page while maintaining WordArt formatting in C#
// Tags: Aspose.Cells PDFSaveOptions WordArt preservation | Excel to PDF conversion gradient fill accuracy | C# enumerate WordArt shapes Aspose.Cells | PDF/A-1b compliance Excel export Aspose.Cells | OnePagePerSheet PDF export Aspose.Cells

using System;
using System.IO;
using Aspose.Cells;
using Aspose.Cells.Drawing;
using Aspose.Cells.Rendering;

namespace WordArtToPdfConverter
{
    // The sample program validates input arguments, loads an .xlsx workbook with Aspose.Cells, logs any WordArt shapes found, configures PdfSaveOptions (including PDF/A‑1b compliance and OnePagePerSheet) to retain visual fidelity of gradient fills, and saves the workbook as a PDF while handling errors.
    class Program
    {
        static void Main(string[] args)
        {
            // Validate command‑line arguments
            if (args.Length < 1 || args.Length > 2)
            {
                Console.WriteLine("Usage: WordArtToPdfConverter <input.xlsx> [output.pdf]");
                return;
            }

            string inputPath = args[0];
            if (!File.Exists(inputPath))
            {
                Console.WriteLine($"Error: Input file \"{inputPath}\" does not exist.");
                return;
            }

            string outputPath = args.Length == 2 ? args[1] : Path.ChangeExtension(inputPath, ".pdf");

            try
            {
                // Load the workbook safely
                Workbook workbook = new Workbook(inputPath);

                // Log WordArt shapes found (optional, helps verify presence)
                int wordArtCount = 0;
                foreach (Worksheet sheet in workbook.Worksheets)
                {
                    foreach (Shape shape in sheet.Shapes)
                    {
                        if (shape.IsWordArt)
                        {
                            wordArtCount++;
                            Console.WriteLine(
                                $"Found WordArt in sheet \"{sheet.Name}\" at position (Row:{shape.UpperLeftRow}, Column:{shape.UpperLeftColumn})");
                        }
                    }
                }
                Console.WriteLine($"Total WordArt shapes detected: {wordArtCount}");

                // Configure PDF save options to preserve visual fidelity
                PdfSaveOptions pdfOptions = new PdfSaveOptions
                {
                    // Use PDF/A‑1b compliance for broad compatibility
                    Compliance = PdfCompliance.PdfA1b,

                    // Render each worksheet on a separate page (keeps layout intact)
                    OnePagePerSheet = true
                };

                // Save the workbook as PDF using the options
                workbook.Save(outputPath, pdfOptions);

                Console.WriteLine($"Conversion successful. PDF saved to \"{outputPath}\"");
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
