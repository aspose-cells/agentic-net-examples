// Title: Convert an HTML file to PDF with 1 cm margins using Aspose.Cells for .NET (C#)
// Common Searches: C# Aspose.Cells convert HTML to PDF with 1 cm page margins | how to set custom margins when saving PDF from HTML workbook in Aspose.Cells | Aspose.Cells load HTML and export to PDF with specific margin size | apply centimeter margins to PDF output generated from HTML using Aspose.Cells C# | set worksheet PageSetup margins before PDF conversion in Aspose.Cells
// Tags: Aspose.Cells HTML to PDF custom margin example | C# PageSetup margin settings for PDF export | PdfSaveOptions configuration in Aspose.Cells | LoadOptions for HTML workbook in Aspose.Cells | worksheet margin adjustment Aspose.Cells

using System;
using Aspose.Cells;
using Aspose.Cells.Rendering;

// The sample loads an HTML file into an Aspose.Cells Workbook, sets each worksheet's page margins to 1 cm (converted to points), and saves the workbook as a PDF using PdfSaveOptions.
class Program
{
    // Conversion constants
    private const double CentimeterToPoints = 28.3464567; // 1 cm = 28.3464567 points

    static void Main(string[] args)
    {
        // Validate arguments
        if (args.Length != 2)
        {
            Console.WriteLine("Usage: Program.exe <inputHtmlPath> <outputPdfPath>");
            return;
        }

        string inputHtmlPath = args[0];
        string outputPdfPath = args[1];

        try
        {
            // Load the HTML file into a workbook
            LoadOptions loadOptions = new LoadOptions(LoadFormat.Html);
            Workbook workbook = new Workbook(inputHtmlPath, loadOptions);

            // Apply 1 cm margins to every worksheet
            foreach (Worksheet sheet in workbook.Worksheets)
            {
                sheet.PageSetup.TopMargin = CentimeterToPoints;
                sheet.PageSetup.BottomMargin = CentimeterToPoints;
                sheet.PageSetup.LeftMargin = CentimeterToPoints;
                sheet.PageSetup.RightMargin = CentimeterToPoints;
            }

            // Prepare PDF save options (default options are sufficient for this task)
            PdfSaveOptions pdfOptions = new PdfSaveOptions();

            // Save the workbook as PDF
            workbook.Save(outputPdfPath, pdfOptions);

            Console.WriteLine($"HTML file \"{inputHtmlPath}\" successfully converted to PDF \"{outputPdfPath}\" with 1 cm margins on all sides.");
        }
        catch (Exception ex)
        {
            Console.WriteLine("An error occurred during conversion:");
            Console.WriteLine(ex.Message);
        }
    }
}
