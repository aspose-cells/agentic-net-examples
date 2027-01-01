// Title: Merge cells P15:Q17, set a mm-dd-yyyy date format, and export the worksheet to PDF using Aspose.Cells for .NET (C#)
// Common Searches: C# Aspose.Cells merge range P15:Q17 and apply custom date format before saving as PDF | apply mm-dd-yyyy number format to merged cells in Aspose.Cells and export to PDF | Aspose.Cells .NET export merged cells with date style to PDF using PdfSaveOptions | load Excel workbook, merge cells, format as date, and convert to PDF with Aspose.Cells C#
// Tags: merge cells range Aspose.Cells C# | custom date number format mm-dd-yyyy Aspose.Cells | export worksheet to PDF Aspose.Cells | PdfSaveOptions usage Aspose.Cells | apply style to merged cells Aspose.Cells

using System;
using Aspose.Cells;
using Aspose.Cells.Rendering;

// The example loads an Excel workbook, merges the range P15:Q17 on the first worksheet, creates a style with the custom date format "mm-dd-yyyy" and applies it to the merged area, then saves the workbook as a PDF using default PdfSaveOptions.
class Program
{
    static void Main(string[] args)
    {
        // Paths for input workbook and output PDF.
        // Ensure that the input file exists at the specified location.
        string inputPath = "input.xlsx";
        string outputPath = "output.pdf";

        try
        {
            // Load the workbook from the file system.
            Workbook workbook = new Workbook(inputPath);

            // Access the first worksheet (index 0).
            Worksheet worksheet = workbook.Worksheets[0];

            // Merge the range P15:Q17.
            // Row and column indexes are zero‑based.
            // P = column 15, Q = column 16, row 15 = index 14.
            // Merge 3 rows (15‑17) and 2 columns (P‑Q).
            worksheet.Cells.Merge(14, 15, 3, 2);

            // Create a style with the desired date format.
            Style dateStyle = workbook.CreateStyle();
            dateStyle.Custom = "mm-dd-yyyy";

            // Apply the style to the top‑left cell of the merged area (P15).
            worksheet.Cells["P15"].SetStyle(dateStyle);

            // Prepare PDF save options (default options are sufficient for this task).
            PdfSaveOptions pdfOptions = new PdfSaveOptions();

            // Save the workbook as a PDF file.
            workbook.Save(outputPath, pdfOptions);

            Console.WriteLine($"Workbook successfully processed and saved as PDF: {outputPath}");
        }
        catch (Exception ex)
        {
            // Output any errors that occur during processing.
            Console.WriteLine("An error occurred:");
            Console.WriteLine(ex.Message);
        }
    }
}
