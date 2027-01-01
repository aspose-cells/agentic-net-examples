// Title: Convert an Excel workbook containing WordArt to a PDF with owner‑password protection that disables editing of gradient layers using Aspose.Cells for .NET
// Common Searches: Aspose.Cells C# convert Excel workbook with WordArt to PDF and set owner password | How to block gradient layer editing in a PDF generated from Excel using Aspose.Cells | C# PdfSaveOptions security settings to prevent document modifications in Aspose.Cells | Create WordArt shape in Excel and export to a secured PDF with Aspose.Cells | Aspose.Cells PDF protection allowing printing but disabling edits
// Tags: Excel to PDF conversion with WordArt Aspose.Cells | PdfSaveOptions security configuration Aspose.Cells | owner password PDF protection Aspose.Cells | disable document modification Aspose.Cells PDF | gradient layer edit restriction PDF Aspose.Cells

using System;
using System.IO;
using Aspose.Cells;
using Aspose.Cells.Drawing;
using Aspose.Cells.Rendering;
using Aspose.Cells.Rendering.PdfSecurity;

namespace WordArtPdfSecurityDemo
{
    // The example loads an existing Excel workbook (or creates one with a WordArt shape), configures PdfSaveOptions with PdfSecurityOptions to set an owner password, allow printing and content extraction, and disallow modifications. It then saves the workbook as a PDF, producing a file where editing—including changes to gradient layers—is prohibited.
    class Program
    {
        static void Main(string[] args)
        {
            const string inputFile = "WordArtWorkbook.xlsx";
            const string outputPdf = "WordArtProtected.pdf";

            try
            {
                // 1. Load existing workbook or create a new one with WordArt
                Workbook workbook;
                if (File.Exists(inputFile))
                {
                    workbook = new Workbook(inputFile);
                }
                else
                {
                    workbook = new Workbook();
                    Worksheet sheet = workbook.Worksheets[0];

                    // Add WordArt shape
                    Shape wordArt = sheet.Shapes.AddWordArt(
                        PresetWordArtStyle.WordArtStyle1,
                        "Confidential",
                        2,   // topRow
                        10,  // top offset (pixels)
                        2,   // leftColumn
                        10,  // left offset (pixels)
                        100, // height (pixels)
                        300  // width (pixels)
                    );

                    // Customize appearance
                    wordArt.Font.Size = 24;
                    wordArt.Font.Color = System.Drawing.Color.Red;
                    wordArt.Fill.FillType = FillType.Solid;
                    wordArt.Fill.SolidFill.Color = System.Drawing.Color.Yellow;

                    workbook.Save(inputFile);
                    Console.WriteLine($"Created workbook with WordArt and saved as '{inputFile}'.");
                }

                // 2. Configure PDF security options
                PdfSaveOptions pdfOptions = new PdfSaveOptions();

                PdfSecurityOptions security = new PdfSecurityOptions
                {
                    OwnerPassword = "ownerPassword123",
                    UserPassword = string.Empty,
                    PrintPermission = true,                 // allow printing
                    ExtractContentPermission = true,        // allow copying content
                    ModifyDocumentPermission = false        // disallow modifications
                };

                pdfOptions.SecurityOptions = security;

                // 3. Save workbook as PDF with security restrictions
                workbook.Save(outputPdf, pdfOptions);
                Console.WriteLine($"Workbook successfully converted to PDF with security restrictions: '{outputPdf}'.");
                Console.WriteLine("Allowed actions: Print, Copy Content.");
                Console.WriteLine("Editing (including gradient layer modifications) is disabled.");
            }
            catch (Exception ex)
            {
                Console.WriteLine("An error occurred during processing:");
                Console.WriteLine(ex.Message);
                Console.WriteLine(ex.StackTrace);
            }
        }
    }
}
