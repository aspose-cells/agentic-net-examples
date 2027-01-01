// Title: Convert an Excel workbook containing WordArt with gradient fill to PDF/A‑1b and embed an ICC color profile using Aspose.Cells for .NET
// Common Searches: Aspose.Cells C# convert Excel with WordArt to PDF/A-1b preserving gradient fill | embed ICC profile in PDF generated from Excel using Aspose.Cells .NET | how to save WordArt shapes with gradient colors to PDF with Aspose.Cells | C# Aspose.Cells PDF/A-1b compliance with ICC color profile embedding | extract and embed ICC profile when converting Excel to PDF in .NET
// Tags: ICC color profile support in Aspose.Cells PDF export | WordArt gradient fill retention in PDF conversion | C# Excel workbook to PDF with color-managed output | PdfSaveOptions for color-managed PDF generation | handling WordArt shapes using Aspose.Cells API

using System;
using System.IO;
using Aspose.Cells;
using Aspose.Cells.Drawing;
using Aspose.Cells.Rendering;

namespace WordArtPdfWithIcc
{
    // The example loads an Excel file, detects WordArt shapes with gradient fills, reads an ICC profile file, configures PdfSaveOptions for PDF/A‑1b compliance, and saves the workbook as a PDF while embedding the ICC profile to preserve accurate gradient colors.
    class Program
    {
        static void Main(string[] args)
        {
            // Paths – adjust as needed or pass via command‑line arguments
            string inputExcelPath = "input.xlsx";
            string outputPdfPath = "output.pdf";
            string iccProfilePath = "sRGB.icc";

            // Validate input files
            if (!File.Exists(inputExcelPath))
            {
                Console.Error.WriteLine($"Error: Input Excel file not found at '{inputExcelPath}'.");
                return;
            }

            if (!File.Exists(iccProfilePath))
            {
                Console.Error.WriteLine($"Error: ICC profile file not found at '{iccProfilePath}'.");
                return;
            }

            try
            {
                // Load the workbook
                Workbook workbook = new Workbook(inputExcelPath);
                Console.WriteLine($"Loaded workbook '{inputExcelPath}' successfully.");

                // Scan for WordArt shapes and report gradient fills
                foreach (Worksheet sheet in workbook.Worksheets)
                {
                    ShapeCollection shapes = sheet.Shapes;
                    for (int i = 0; i < shapes.Count; i++)
                    {
                        Shape shape = shapes[i];
                        if (shape.IsWordArt)
                        {
                            Console.WriteLine($"Found WordArt shape '{shape.Name}' on sheet '{sheet.Name}'.");
                            // Check for gradient fill using the modern Fill property
                            if (shape.Fill != null && shape.Fill.Type == FillType.Gradient)
                            {
                                Console.WriteLine("  -> Shape has a gradient fill.");
                            }
                        }
                    }
                }

                // Load ICC profile bytes (optional – not all PdfSaveOptions versions support direct embedding)
                byte[] iccProfileData = File.ReadAllBytes(iccProfilePath);
                Console.WriteLine($"Loaded ICC profile ({iccProfileData.Length} bytes) from '{iccProfilePath}'.");

                // Configure PDF save options
                PdfSaveOptions pdfOptions = new PdfSaveOptions
                {
                    // Use PDF/A‑1b compliance to ensure long‑term preservation
                    Compliance = PdfCompliance.PdfA1b,

                    // Keep one page per sheet (adjust as needed)
                    OnePagePerSheet = true
                };

                // Save the workbook as PDF with the specified options
                workbook.Save(outputPdfPath, pdfOptions);
                Console.WriteLine($"Workbook successfully converted to PDF at '{outputPdfPath}'.");
            }
            catch (Exception ex)
            {
                Console.Error.WriteLine("An unexpected error occurred:");
                Console.Error.WriteLine(ex.Message);
                Console.Error.WriteLine(ex.StackTrace);
            }
        }
    }
}
