// Title: Generate a PDF that contains only the B2:C4 worksheet‑scoped range using Aspose.Cells in C#
// Common Searches: how to export only a specific cell range to PDF with Aspose.Cells C# | set print area programmatically in Aspose.Cells before saving as PDF | Aspose.Cells export named range B2:C4 to PDF .NET | C# create PDF from selected worksheet area using Aspose.Cells | Aspose.Cells PDF export limited to defined print area
// Tags: Aspose.Cells print area PDF export | C# export worksheet range to PDF | PdfSaveOptions OnePagePerSheet configuration | worksheet scoped named range handling Aspose.Cells | generate PDF from selected cells .NET

using System;
using Aspose.Cells;
using Aspose.Cells.Rendering;

namespace AsposeCellsPdfNamedRangeDemo
{
    // The example creates a workbook, fills a 5x5 grid, defines the print area as B2:C4 on the first worksheet, and saves the workbook as a PDF. Only the specified range is rendered thanks to the PrintArea setting and PdfSaveOptions with OnePagePerSheet enabled, with error handling for robustness.
    class Program
    {
        static void Main(string[] args)
        {
            const string outputPdfPath = "NamedRangeOnly.pdf";

            try
            {
                // 1. Create a new workbook and fill sample data
                using (Workbook workbook = new Workbook())
                {
                    Worksheet sheet = workbook.Worksheets[0];
                    sheet.Name = "DataSheet";

                    for (int row = 0; row < 5; row++)
                    {
                        for (int col = 0; col < 5; col++)
                        {
                            sheet.Cells[row, col].PutValue($"R{row + 1}C{col + 1}");
                        }
                    }

                    // 2. Define the area we want to export (B2:C4)
                    //    In newer Aspose.Cells versions the worksheet‑scoped Names collection
                    //    may not be available; we can directly use the address for the print area.
                    const string printArea = "B2:C4";
                    sheet.PageSetup.PrintArea = printArea;
                    Console.WriteLine($"Print area set to: {sheet.PageSetup.PrintArea}");

                    // 3. Save the workbook as PDF – only the defined print area will be rendered
                    PdfSaveOptions pdfOptions = new PdfSaveOptions
                    {
                        OnePagePerSheet = true
                    };

                    workbook.Save(outputPdfPath, pdfOptions);
                    Console.WriteLine($"PDF successfully created at '{outputPdfPath}'.");
                }
            }
            catch (Exception ex)
            {
                Console.WriteLine("An error occurred while generating the PDF:");
                Console.WriteLine(ex.Message);
                Console.WriteLine(ex.StackTrace);
            }
        }
    }
}
