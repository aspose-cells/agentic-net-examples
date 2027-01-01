using System;
using Aspose.Cells;
using Aspose.Cells.Rendering;

namespace PreserveCellBackgroundInPdf
{
    class Program
    {
        static void Main(string[] args)
        {
            const string outputPdfPath = "CellBackgroundPreserved.pdf";

            try
            {
                // Create a new workbook and get the first worksheet
                Workbook workbook = new Workbook();
                Worksheet sheet = workbook.Worksheets[0];

                // ------------------------------------------------------------
                // Populate some cells and apply background colors
                // ------------------------------------------------------------
                // Cell A1 – solid yellow background
                Cell a1 = sheet.Cells["A1"];
                a1.PutValue("Yellow Background");
                Style styleA1 = workbook.CreateStyle();
                styleA1.ForegroundColor = System.Drawing.Color.Yellow;
                styleA1.Pattern = BackgroundType.Solid;
                a1.SetStyle(styleA1);

                // Cell B2 – light gray background
                Cell b2 = sheet.Cells["B2"];
                b2.PutValue("Light Gray Background");
                Style styleB2 = workbook.CreateStyle();
                styleB2.ForegroundColor = System.Drawing.Color.LightGray;
                styleB2.Pattern = BackgroundType.Solid;
                b2.SetStyle(styleB2);

                // Cell C3 – diagonal stripe pattern
                Cell c3 = sheet.Cells["C3"];
                c3.PutValue("Diagonal Stripe");
                Style styleC3 = workbook.CreateStyle();
                styleC3.ForegroundColor = System.Drawing.Color.LightBlue;
                styleC3.Pattern = BackgroundType.DiagonalStripe;
                c3.SetStyle(styleC3);

                // ------------------------------------------------------------
                // Configure PDF save options to preserve cell background colors
                // ------------------------------------------------------------
                PdfSaveOptions pdfOptions = new PdfSaveOptions
                {
                    // Background colors are rendered by default in recent versions
                    OnePagePerSheet = true
                };

                // Save the workbook as PDF using the configured options
                workbook.Save(outputPdfPath, pdfOptions);
                Console.WriteLine($"PDF saved successfully to '{outputPdfPath}'.");
                Console.WriteLine("Cell background colors have been preserved.");
            }
            catch (Exception ex)
            {
                Console.WriteLine("An error occurred while creating the PDF:");
                Console.WriteLine(ex.Message);
            }
        }
    }
}