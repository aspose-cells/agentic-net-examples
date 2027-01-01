using System;
using System.IO;
using Aspose.Cells;

namespace ReplaceWorksheetBackground
{
    class Program
    {
        static void Main(string[] args)
        {
            // Paths to the input workbook, the new background JPEG file, and the output workbook.
            const string inputWorkbookPath = "input.xlsx";
            const string newBackgroundImagePath = "newBackground.jpg";
            const string outputWorkbookPath = "output.xlsx";

            // Validate input files.
            if (!File.Exists(inputWorkbookPath))
            {
                Console.WriteLine($"Error: Workbook file \"{inputWorkbookPath}\" not found.");
                return;
            }

            if (!File.Exists(newBackgroundImagePath))
            {
                Console.WriteLine($"Error: Background image file \"{newBackgroundImagePath}\" not found.");
                return;
            }

            try
            {
                // Load the workbook.
                Workbook workbook = new Workbook(inputWorkbookPath);

                // Get the first worksheet (adjust index or name as needed).
                Worksheet worksheet = workbook.Worksheets[0];

                // ------------------------------------------------------------
                // Preserve current page‑setup settings.
                // ------------------------------------------------------------
                var originalOrientation   = worksheet.PageSetup.Orientation;
                var originalPaperSize     = worksheet.PageSetup.PaperSize;
                var originalTopMargin     = worksheet.PageSetup.TopMargin;
                var originalBottomMargin  = worksheet.PageSetup.BottomMargin;
                var originalLeftMargin    = worksheet.PageSetup.LeftMargin;
                var originalRightMargin   = worksheet.PageSetup.RightMargin;
                var originalHeaderMargin  = worksheet.PageSetup.HeaderMargin;
                var originalFooterMargin  = worksheet.PageSetup.FooterMargin;
                var originalFitToPagesTall = worksheet.PageSetup.FitToPagesTall;
                var originalFitToPagesWide = worksheet.PageSetup.FitToPagesWide;
                var originalPrintArea     = worksheet.PageSetup.PrintArea;

                // ------------------------------------------------------------
                // Replace the worksheet background image with a new JPEG.
                // ------------------------------------------------------------
                byte[] imageData;
                try
                {
                    imageData = File.ReadAllBytes(newBackgroundImagePath);
                }
                catch (Exception ex)
                {
                    Console.WriteLine($"Error reading background image: {ex.Message}");
                    return;
                }

                // Assign the image data to the worksheet background.
                worksheet.BackgroundImage = imageData;

                // ------------------------------------------------------------
                // Re‑apply the preserved page‑setup settings (in case they were altered).
                // ------------------------------------------------------------
                worksheet.PageSetup.Orientation   = originalOrientation;
                worksheet.PageSetup.PaperSize     = originalPaperSize;
                worksheet.PageSetup.TopMargin     = originalTopMargin;
                worksheet.PageSetup.BottomMargin  = originalBottomMargin;
                worksheet.PageSetup.LeftMargin    = originalLeftMargin;
                worksheet.PageSetup.RightMargin   = originalRightMargin;
                worksheet.PageSetup.HeaderMargin  = originalHeaderMargin;
                worksheet.PageSetup.FooterMargin  = originalFooterMargin;
                worksheet.PageSetup.FitToPagesTall = originalFitToPagesTall;
                worksheet.PageSetup.FitToPagesWide = originalFitToPagesWide;
                worksheet.PageSetup.PrintArea     = originalPrintArea;

                // Save the modified workbook.
                workbook.Save(outputWorkbookPath, SaveFormat.Xlsx);

                Console.WriteLine($"Background image replaced successfully. Workbook saved as \"{outputWorkbookPath}\".");
            }
            catch (Exception ex)
            {
                Console.WriteLine("An error occurred while processing the workbook:");
                Console.WriteLine(ex.Message);
            }
        }
    }
}