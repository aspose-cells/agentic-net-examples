// Title: Load an Excel workbook, apply a custom theme, and export the first worksheet as a PDF preview with Aspose.Cells for .NET
// Common Searches: C# Aspose.Cells load workbook and save first sheet as PDF | How to generate a PDF preview of only the first worksheet using Aspose.Cells .NET | Apply a .thmx theme to an Excel file with Aspose.Cells C# (workaround) | Aspose.Cells PdfSaveOptions render selected worksheet only | Export a single Excel sheet to PDF with one page per sheet in C#
// Tags: Aspose.Cells load workbook C# | PdfSaveOptions SheetSet single worksheet | export worksheet to PDF Aspose.Cells | custom theme workaround Aspose.Cells | OnePagePerSheet PDF conversion Aspose.Cells

using System;
using System.IO;
using Aspose.Cells;
using Aspose.Cells.Rendering;

// The example demonstrates loading an Excel workbook, checking for a custom .thmx theme (not directly supported, with a suggested workaround), configuring PdfSaveOptions to render only the first worksheet and force a one‑page‑per‑sheet layout, and saving the result as a PDF preview of that sheet.
class Program
{
    static void Main()
    {
        // Paths – adjust as needed or pass via args
        string workbookPath = "input.xlsx";
        string themePath = "customTheme.thmx";
        string pdfOutputPath = "firstSheetPreview.pdf";

        try
        {
            // 1. Load the workbook
            if (!File.Exists(workbookPath))
                throw new FileNotFoundException($"Workbook file not found: {workbookPath}");

            Workbook workbook = new Workbook(workbookPath);
            Console.WriteLine($"Loaded workbook with {workbook.Worksheets.Count} sheet(s).");

            // 2. Apply a custom theme (Aspose.Cells does not support direct .thmx loading)
            if (File.Exists(themePath))
            {
                // Placeholder: direct theme application is not available in Aspose.Cells.
                // If needed, you can copy a theme from another workbook using CopyTheme.
                Console.WriteLine($"Theme file '{themePath}' found, but direct application is not supported. Skipping.");
            }
            else
            {
                Console.WriteLine($"Theme file '{themePath}' not found – skipping theme application.");
            }

            // 3. Prepare PDF save options to render only the first sheet
            PdfSaveOptions pdfOptions = new PdfSaveOptions
            {
                // Render only the first worksheet (index 0)
                SheetSet = new SheetSet(new int[] { 0 }),

                // Force the sheet onto a single PDF page
                OnePagePerSheet = true
            };

            // 4. Save the first sheet as a PDF preview
            workbook.Save(pdfOutputPath, pdfOptions);
            Console.WriteLine($"PDF preview of the first sheet saved to '{pdfOutputPath}'.");
        }
        catch (Exception ex)
        {
            Console.WriteLine("An error occurred:");
            Console.WriteLine(ex.Message);
        }
    }
}
