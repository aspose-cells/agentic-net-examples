// Title: How to print visible cell comments with custom font styling when converting an Excel workbook to PDF using Aspose.Cells for .NET
// Common Searches: Aspose.Cells C# export Excel to PDF with cell comments visible | C# save workbook as PDF preserving comment font and color Aspose.Cells | Print cell comments in PDF using PdfSaveOptions Aspose.Cells .NET | Include formatted comments when converting Excel to PDF with Aspose.Cells | Aspose.Cells PDF export visible comments formatting example C#
// Tags: export workbook to PDF with visible comments | custom comment formatting Aspose.Cells | PdfSaveOptions PDF/A compliance | render cell comments in PDF | Aspose.Cells comment styling PDF export

using System;
using System.Drawing;
using Aspose.Cells;
using Aspose.Cells.Rendering;

// The example creates a workbook, adds formatted comments to cells, makes them visible, configures PdfSaveOptions (including optional PDF/A‑1b compliance), and saves the workbook as a PDF where the visible comments retain their custom font, size, and color.
class Program
{
    static void Main()
    {
        try
        {
            // -----------------------------------------------------------------
            // 1. Create a workbook and populate it with sample data
            // -----------------------------------------------------------------
            Workbook workbook = new Workbook();
            Worksheet sheet = workbook.Worksheets[0];

            // Header row
            sheet.Cells["A1"].PutValue("Product");
            sheet.Cells["B1"].PutValue("Price");

            // Data rows
            sheet.Cells["A2"].PutValue("Apple");
            sheet.Cells["B2"].PutValue(1.20);
            sheet.Cells["A3"].PutValue("Banana");
            sheet.Cells["B3"].PutValue(0.80);

            // -----------------------------------------------------------------
            // 2. Add comments with custom formatting
            // -----------------------------------------------------------------
            // Comment for cell A2
            int commentIdx = sheet.Comments.Add("A2");
            Comment commentA2 = sheet.Comments[commentIdx];
            commentA2.Note = "Fresh apples from the orchard.";
            commentA2.Font.Name = "Arial";
            commentA2.Font.Size = 10;
            commentA2.Font.Color = Color.Blue;
            commentA2.IsVisible = true; // make sure the comment is visible in the sheet

            // Comment for cell B2
            commentIdx = sheet.Comments.Add("B2");
            Comment commentB2 = sheet.Comments[commentIdx];
            commentB2.Note = "Price per unit (USD).";
            commentB2.Font.Name = "Calibri";
            commentB2.Font.Size = 9;
            commentB2.Font.Color = Color.DarkGreen;
            commentB2.IsVisible = true;

            // -----------------------------------------------------------------
            // 3. Configure PDF save options (comments are printed when visible)
            // -----------------------------------------------------------------
            PdfSaveOptions pdfOptions = new PdfSaveOptions
            {
                // Optional: set PDF/A compliance if required
                Compliance = PdfCompliance.PdfA1b
                // No explicit PrintComments property in this version; visible comments are rendered automatically
            };

            // -----------------------------------------------------------------
            // 4. Save the workbook as PDF preserving comment formatting
            // -----------------------------------------------------------------
            string outputPdf = "WorkbookWithComments.pdf";
            workbook.Save(outputPdf, pdfOptions);

            Console.WriteLine($"Workbook successfully saved to PDF with comments: {outputPdf}");
        }
        catch (Exception ex)
        {
            Console.WriteLine("An error occurred:");
            Console.WriteLine(ex.Message);
        }
    }
}
