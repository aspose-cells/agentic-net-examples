// Title: Convert an Excel workbook with slicers to PDF in C# using Aspose.Cells while keeping slicer visuals
// Common Searches: C# code to save an Excel file containing slicers as PDF with Aspose.Cells | How to retain slicer graphics when converting Excel to PDF using Aspose.Cells .NET | Aspose.Cells PdfSaveOptions settings for preserving slicer appearance in PDF export | Export workbook with slicers to PDF in .NET without losing slicer formatting | Aspose.Cells PDF export slicer rendering example in C#
// Tags: Aspose.Cells PdfSaveOptions slicer rendering | C# Excel to PDF conversion with slicers | preserve slicer graphics Aspose.Cells | Excel workbook PDF export slicer appearance | OnePagePerSheet false Aspose.Cells PDF

using System;
using System.IO;
using Aspose.Cells;
using Aspose.Cells.Rendering;
using Aspose.Cells.Rendering.PdfSecurity; // for PdfSecurityOptions if needed

namespace SlicerPdfExport
{
    // The example loads an Excel workbook, checks for slicers, configures PdfSaveOptions (including OnePagePerSheet = false) to render slicer graphics, and saves the workbook as a PDF; optional PDF security settings are also demonstrated.
    class Program
    {
        static void Main(string[] args)
        {
            // -----------------------------------------------------------------
            // Expected arguments:
            //   args[0] - full path to the source workbook (must contain slicers)
            //   args[1] - full path where the resulting PDF will be saved
            // If arguments are missing, default file names in the executable folder are used.
            // -----------------------------------------------------------------
            string inputPath = args.Length > 0 ? args[0] : "WorkbookWithSlicers.xlsx";
            string outputPath = args.Length > 1 ? args[1] : "WorkbookWithSlicers.pdf";

            // Ensure the input file exists before attempting to load it
            if (!File.Exists(inputPath))
            {
                Console.Error.WriteLine($"Input file not found: {inputPath}");
                return;
            }

            Console.WriteLine($"Loading workbook from: {inputPath}");
            Workbook workbook;
            try
            {
                workbook = new Workbook(inputPath);
            }
            catch (Exception ex)
            {
                Console.Error.WriteLine($"Failed to load workbook. Error: {ex.Message}");
                return;
            }

            // Verify that the workbook actually contains slicers.
            bool hasSlicers = false;
            foreach (Worksheet ws in workbook.Worksheets)
            {
                if (ws.Slicers != null && ws.Slicers.Count > 0)
                {
                    hasSlicers = true;
                    Console.WriteLine($"Worksheet \"{ws.Name}\" contains {ws.Slicers.Count} slicer(s).");
                }
            }

            if (!hasSlicers)
            {
                Console.Error.WriteLine("The workbook does not contain any slicers. The PDF will be generated without slicer graphics.");
            }

            // -----------------------------------------------------------------
            // Configure PDF save options.
            // -----------------------------------------------------------------
            PdfSaveOptions pdfOptions = new PdfSaveOptions
            {
                // Preserve slicer appearance – slicers are rendered by default.
                OnePagePerSheet = false

                // Optional: set compliance level if PDF/A is required
                // Compliance = PdfCompliance.PdfA1b,
            };

            // -----------------------------------------------------------------
            // (Optional) Add PDF security – not required for the task but shown for completeness.
            // -----------------------------------------------------------------
            //PdfSecurityOptions security = new PdfSecurityOptions
            //{
            //    UserPassword = "user123",
            //    OwnerPassword = "owner123",
            //    Permissions = PdfPermissions.Print | PdfPermissions.CopyContent
            //};
            //pdfOptions.SecurityOptions = security;

            // -----------------------------------------------------------------
            // Save the workbook as PDF.
            // -----------------------------------------------------------------
            Console.WriteLine($"Saving PDF to: {outputPath}");
            try
            {
                workbook.Save(outputPath, pdfOptions);
                Console.WriteLine("PDF saved successfully.");
            }
            catch (Exception ex)
            {
                Console.Error.WriteLine($"Failed to save PDF. Error: {ex.Message}");
            }
        }
    }
}
