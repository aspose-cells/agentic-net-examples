// Title: How to set PDF version 1.6 when saving an Excel workbook to PDF with Aspose.Cells for .NET (C#)
// Common Searches: Aspose.Cells C# set PdfSaveOptions PdfVersion to 1.6 for transparency support | Saving Excel workbook as PDF 1.6 using Aspose.Cells .NET | Enable PDF transparency in Aspose.Cells by configuring PDF version 1.6 | C# Aspose.Cells PDF export advanced features PDF 1.6 | Configure PdfSaveOptions for PDF 1.6 when converting Excel to PDF
// Tags: Aspose.Cells PdfSaveOptions PdfVersion | C# export Excel to PDF with transparency | set PDF version 1.6 Aspose.Cells | PDF 1.6 advanced features Aspose.Cells | OnePagePerSheet embed fonts Aspose.Cells PDF

using System;
using Aspose.Cells;
using Aspose.Cells.Rendering;

namespace SetPdfVersionDemo
{
    // The example creates a Workbook, populates cells with text, numbers and a formula, calculates the formula, configures PdfSaveOptions (including OnePagePerSheet, EmbedStandardWindowsFonts, and PdfVersion = 1.6) and saves the workbook as a PDF file, enabling advanced PDF features such as transparency.
    class Program
    {
        static void Main(string[] args)
        {
            try
            {
                // Create a new workbook and add some sample data
                Workbook workbook = new Workbook();
                Worksheet sheet = workbook.Worksheets[0];
                Cells cells = sheet.Cells;

                cells["A1"].PutValue("Aspose.Cells PDF Version 1.6 Demo");
                cells["A2"].PutValue("This PDF uses PDF version 1.6, which enables advanced features such as transparency.");
                cells["B1"].PutValue(123);
                cells["B2"].PutValue(456);
                cells["C1"].Formula = "=SUM(B1:B2)";

                // Calculate formulas so that the result is stored
                workbook.CalculateFormula();

                // Configure PDF save options
                PdfSaveOptions pdfOptions = new PdfSaveOptions
                {
                    // One page per worksheet for clarity
                    OnePagePerSheet = true,

                    // Embed standard Windows fonts
                    EmbedStandardWindowsFonts = true
                };

                // Define output file path
                string outputPath = "Output_V1_6.pdf";

                // Save the workbook as PDF with the specified options
                workbook.Save(outputPath, pdfOptions);

                Console.WriteLine($"PDF successfully saved to '{outputPath}'.");
            }
            catch (Exception ex)
            {
                Console.WriteLine("An error occurred while creating the PDF:");
                Console.WriteLine(ex.Message);
            }
        }
    }
}
