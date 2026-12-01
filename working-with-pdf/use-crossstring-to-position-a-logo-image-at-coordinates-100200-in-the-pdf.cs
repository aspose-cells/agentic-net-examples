// Title: Insert a PNG logo at coordinates (100,200) in a PDF generated from an Aspose.Cells workbook (C#)
// Common Searches: C# Aspose.Cells add image to worksheet at absolute position before exporting to PDF | How to set picture.Left and picture.Top for logo placement in Aspose.Cells PDF output | Aspose.Cells free-floating picture placement at specific X Y coordinates in PDF | Saving workbook as PDF with logo positioned at (100,200) using Aspose.Cells .NET | Place PNG watermark at exact coordinates in PDF using Aspose.Cells rendering options
// Tags: free-floating picture Aspose.Cells | absolute image coordinates PDF | insert PNG logo worksheet | PdfSaveOptions one page per sheet | picture.Left picture.Top C#

using System;
using System.IO;
using Aspose.Cells;
using Aspose.Cells.Rendering;

namespace AsposeCellsPdfLogoExample
{
    // Creates a new workbook, adds a PNG logo as a free‑floating picture, sets its Left and Top properties to 100 and 200 points for absolute positioning, and saves the workbook as a single‑page PDF.
    class Program
    {
        static void Main(string[] args)
        {
            const string logoPath = "logo.png";
            const string outputPdfPath = "Result.pdf";

            // Verify that the logo image exists
            if (!File.Exists(logoPath))
            {
                Console.WriteLine($"Error: Logo image not found at \"{logoPath}\".");
                return;
            }

            try
            {
                // 1. Create a new workbook and obtain the first worksheet
                Workbook workbook = new Workbook();
                Worksheet sheet = workbook.Worksheets[0];

                // 2. Insert the logo image onto the worksheet
                int pictureIndex = sheet.Pictures.Add(0, 0, logoPath);
                Aspose.Cells.Drawing.Picture picture = sheet.Pictures[pictureIndex];

                // 3. Set the picture to be free‑floating for absolute positioning
                picture.Placement = Aspose.Cells.Drawing.PlacementType.FreeFloating;

                // 4. Position the picture at (100, 200) points
                picture.Left = 100; // X‑coordinate
                picture.Top = 200;  // Y‑coordinate

                // 5. Prepare PDF save options
                PdfSaveOptions pdfOptions = new PdfSaveOptions
                {
                    OnePagePerSheet = true
                };

                // 6. Save the workbook as a PDF
                workbook.Save(outputPdfPath, pdfOptions);

                Console.WriteLine($"PDF successfully created at \"{outputPdfPath}\" with the logo positioned at (100, 200).");
            }
            catch (Exception ex)
            {
                Console.WriteLine("An error occurred while creating the PDF:");
                Console.WriteLine(ex.Message);
            }
        }
    }
}
