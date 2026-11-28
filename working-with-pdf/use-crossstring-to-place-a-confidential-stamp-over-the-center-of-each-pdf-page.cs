// Title: Create a centered 'Confidential' stamp on each page while converting an Excel workbook to PDF using Aspose.Cells for .NET (C#)
// Common Searches: Aspose.Cells C# add centered confidential stamp to PDF pages during Excel to PDF conversion | How to overlay a rectangle shape as a watermark on every page of a PDF generated from Excel with Aspose.Cells | C# code to place a red 'Confidential' label in the middle of each PDF page using Aspose.Cells | Center a custom text shape on A4-sized PDF pages when saving a workbook with Aspose.Cells | Apply the same watermark to all worksheets before exporting to PDF in Aspose.Cells .NET
// Tags: Aspose.Cells add rectangle shape watermark PDF | centered stamp on A4 page Aspose.Cells | C# Excel to PDF conversion with custom overlay | PdfSaveOptions OnePagePerSheet false Aspose.Cells | confidential text shape overlay Aspose.Cells

using System;
using System.Drawing;
using System.IO;
using Aspose.Cells;
using Aspose.Cells.Drawing;
using Aspose.Cells.Rendering;

// The sample loads (or creates) an Excel workbook, adds a rectangular shape containing the red, bold text "Confidential" centered on an A4‑sized page to every worksheet, and then saves the workbook as a PDF using PdfSaveOptions, resulting in a PDF where each page displays the confidential stamp.
class Program
{
    static void Main()
    {
        const string inputPath = "input.xlsx";
        const string outputPath = "output.pdf";

        try
        {
            // Ensure the input file exists; create a simple workbook if it does not.
            Workbook workbook;
            if (File.Exists(inputPath))
            {
                workbook = new Workbook(inputPath);
            }
            else
            {
                workbook = new Workbook();
                Worksheet ws = workbook.Worksheets[0];
                ws.Cells["A1"].PutValue("Sample data");
                ws.Cells["B2"].PutValue(123);
                Console.WriteLine($"Input file \"{inputPath}\" not found. A sample workbook was created.");
            }

            // Add a "Confidential" stamp to every worksheet
            foreach (Worksheet sheet in workbook.Worksheets)
            {
                // Create a rectangle shape that will act as the stamp
                Shape stamp = sheet.Shapes.AddShape(
                    MsoDrawingType.Rectangle,
                    0, 0, 0, 0,          // position – will be set later
                    250, 60);            // size in points

                // Text and formatting
                stamp.Text = "Confidential";
                stamp.TextHorizontalAlignment = TextAlignmentType.Center;
                stamp.TextVerticalAlignment = TextAlignmentType.Center;
                stamp.Font.Color = Color.Red;
                stamp.Font.Size = 28;
                stamp.Font.IsBold = true;

                // Visual appearance – semi‑transparent yellow background with a red border
                // Note: FillColor and Line.Color may not be available in older versions; they are optional.
                // stamp.FillColor = Color.FromArgb(128, Color.Yellow); // 50 % transparent
                // stamp.Line.Color = Color.Red;
                stamp.Line.Weight = 2;

                // Approximate centre of a standard A4 page (595 × 842 points)
                const float pageWidth = 595f;
                const float pageHeight = 842f;
                stamp.Left = (int)((pageWidth - stamp.Width) / 2f);
                stamp.Top  = (int)((pageHeight - stamp.Height) / 2f);
            }

            // Prepare PDF save options
            PdfSaveOptions pdfOptions = new PdfSaveOptions
            {
                OnePagePerSheet = false
            };

            // Save the workbook as PDF – the stamp will appear on each page
            workbook.Save(outputPath, pdfOptions);

            Console.WriteLine($"PDF successfully created at \"{outputPath}\" with a Confidential stamp on each page.");
        }
        catch (Exception ex)
        {
            Console.Error.WriteLine("An error occurred while processing the workbook:");
            Console.Error.WriteLine(ex.Message);
        }
    }
}
