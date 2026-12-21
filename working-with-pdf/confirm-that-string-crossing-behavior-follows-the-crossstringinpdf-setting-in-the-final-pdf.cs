// Title: C# example to verify PDF string crossing behavior with Aspose.Cells TextCrossType (CrossStringInPdf) setting
// Common Searches: C# Aspose.Cells how to enable string crossing across cells when saving to PDF | verify TextCrossType CrossKeep effect on overflowing text in generated PDF using Aspose.Cells | Aspose.Cells PDF export check long text overflow across adjacent cells C# | sample code for setting CrossStringInPdf (TextCrossType) in Aspose.Cells PDFSaveOptions | debug PDF string crossing behavior in Aspose.Cells workbook C#
// Tags: Aspose.Cells PDF string crossing setting | TextCrossType CrossKeep usage | overflowing cell text PDF export | C# PdfSaveOptions TextCrossType example | validate PDF cell overflow Aspose.Cells

using System;
using Aspose.Cells;
using Aspose.Cells.Rendering;

namespace ConfirmCrossStringInPdf
{
    // The sample creates a workbook, inserts a long string into cell A1, narrows the column to force overflow, sets PdfSaveOptions.TextCrossType to CrossKeep (the .NET equivalent of the CrossStringInPdf option), saves the workbook as a PDF, and prints the applied setting so developers can open the PDF and confirm that the text correctly crosses adjacent cells.
    class Program
    {
        static void Main(string[] args)
        {
            // Path to the output PDF file
            const string outputPdfPath = "CrossStringDemo.pdf";

            // Create a new workbook and get the first worksheet
            Workbook workbook = new Workbook();
            Worksheet sheet = workbook.Worksheets[0];

            // Put a long string into cell A1 that will overflow the cell width
            string longText = "This is a very long piece of text that is expected to cross cell boundaries when rendered to PDF.";
            sheet.Cells["A1"].PutValue(longText);

            // Optionally adjust column width to make overflow more evident
            sheet.Cells.SetColumnWidth(0, 15); // Column A width

            // Create PDF save options
            PdfSaveOptions pdfOptions = new PdfSaveOptions();

            // -----------------------------------------------------------------
            // NOTE: The property that controls string crossing in PDF is named
            //       "CrossStringInPdf" in the Aspose.Cells documentation. In the
            //       .NET SDK the corresponding property is exposed as
            //       TextCrossType on PdfSaveOptions (the same enum used for
            //       ImageOrPrintOptions). If the SDK version you are using has a
            //       different name, replace the assignment below with the correct
            //       property.
            // -----------------------------------------------------------------
            // Set the crossing behavior – for this demo we use CrossKeep which
            // displays the overflowing text across adjacent cells while preserving
            // the original cell contents.
            pdfOptions.TextCrossType = TextCrossType.CrossKeep;

            // Save the workbook as PDF using the configured options
            try
            {
                workbook.Save(outputPdfPath, pdfOptions);
                Console.WriteLine($"PDF saved successfully to '{outputPdfPath}'.");
                Console.WriteLine($"CrossStringInPdf (TextCrossType) was set to: {pdfOptions.TextCrossType}");
                Console.WriteLine("Please open the PDF and verify that the long text crosses adjacent cells as expected.");
            }
            catch (Exception ex)
            {
                Console.WriteLine("An error occurred while saving the PDF:");
                Console.WriteLine(ex.Message);
            }
        }
    }
}
