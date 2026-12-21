// Title: Create a PDF from an Excel workbook with a custom logo cover page using Aspose.Cells for .NET (C#)
// Common Searches: how to add a cover sheet with a logo when converting Excel to PDF using Aspose.Cells C# | Aspose.Cells insert image into first worksheet before PDF export | C# generate PDF from .xlsx with a custom cover page using Aspose.Cells | Aspose.Cells add merged title cell and logo to PDF cover sheet | set PdfSaveOptions to include cover worksheet in Aspose.Cells conversion
// Tags: cover worksheet insertion Aspose.Cells | logo image embedding Aspose.Cells | title cell merging Aspose.Cells PDF | custom PdfSaveOptions Aspose.Cells | Excel to PDF conversion with cover page Aspose.Cells

using System;
using System.IO;
using Aspose.Cells;
using Aspose.Cells.Rendering;
using Aspose.Cells.Drawing;

namespace WorkbookToPdfWithCover
{
    // The example loads an Excel file, inserts a new worksheet named "Cover" at the beginning, places and resizes a PNG logo on that sheet, adds a styled merged title, configures PdfSaveOptions, and saves the workbook as a PDF that includes the custom cover page.
    class Program
    {
        static void Main(string[] args)
        {
            // Paths – adjust as needed or pass via command‑line arguments
            string inputWorkbookPath = "input.xlsx";
            string logoImagePath = "logo.png";
            string outputPdfPath = "output.pdf";

            // Validate input files
            if (!File.Exists(inputWorkbookPath))
            {
                Console.WriteLine($"Error: Input workbook not found at '{inputWorkbookPath}'.");
                return;
            }

            if (!File.Exists(logoImagePath))
            {
                Console.WriteLine($"Error: Logo image not found at '{logoImagePath}'.");
                return;
            }

            try
            {
                // Load the source workbook
                Workbook workbook = new Workbook(inputWorkbookPath);

                // ------------------------------------------------------------
                // 1. Create a cover sheet and insert it as the first worksheet
                // ------------------------------------------------------------
                // Insert a new worksheet at index 0 with the name "Cover"
                Worksheet coverSheet = workbook.Worksheets.Insert(0, SheetType.Worksheet, "Cover");

                // ------------------------------------------------------------
                // 2. Add the logo image to the cover sheet
                // ------------------------------------------------------------
                // Place the picture starting at row 2, column 2 (zero‑based indexes)
                int pictureRow = 2;
                int pictureColumn = 2;
                int pictureIndex = coverSheet.Pictures.Add(pictureRow, pictureColumn, logoImagePath);
                Picture logoPicture = coverSheet.Pictures[pictureIndex];
                // Optional: resize the picture (width/height are in points)
                logoPicture.Width = 300;
                logoPicture.Height = 150;

                // ------------------------------------------------------------
                // 3. Add a title (or any other cover content)
                // ------------------------------------------------------------
                coverSheet.Cells["A1"].PutValue("Report Title");
                Style titleStyle = coverSheet.Cells["A1"].GetStyle();
                titleStyle.Font.Size = 24;
                titleStyle.Font.IsBold = true;
                coverSheet.Cells["A1"].SetStyle(titleStyle);
                // Merge cells to make the title span across the page (A1:F1)
                coverSheet.Cells.Merge(0, 0, 1, 5);

                // ------------------------------------------------------------
                // 4. Configure PDF save options (if any custom settings are required)
                // ------------------------------------------------------------
                PdfSaveOptions pdfOptions = new PdfSaveOptions
                {
                    // Example: enforce PDF/A‑1b compliance
                    // Compliance = PdfCompliance.PdfA1b,
                    // Keep each worksheet on its own page (default is false)
                    OnePagePerSheet = false
                };

                // ------------------------------------------------------------
                // 5. Save the workbook (including the cover sheet) as PDF
                // ------------------------------------------------------------
                workbook.Save(outputPdfPath, pdfOptions);

                Console.WriteLine($"Success: Workbook converted to PDF with cover page at '{outputPdfPath}'.");
            }
            catch (Exception ex)
            {
                Console.WriteLine($"Exception occurred: {ex.Message}");
                Console.WriteLine(ex.StackTrace);
            }
        }
    }
}
