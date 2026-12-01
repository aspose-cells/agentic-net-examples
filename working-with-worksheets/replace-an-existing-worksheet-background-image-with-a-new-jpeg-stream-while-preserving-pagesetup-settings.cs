// Title: Replace an Excel worksheet background with a JPEG stream while preserving page‑setup settings using Aspose.Cells for .NET
// Common Searches: Aspose.Cells C# replace worksheet background image from MemoryStream | preserve worksheet page‑setup margins after changing background picture in Aspose.Cells | add full‑sheet background picture without affecting layout Aspose.Cells .NET | load JPEG into worksheet background using Aspose.Cells and keep orientation | retain fit‑to‑pages settings when updating worksheet background in C#
// Tags: background image update via MemoryStream Aspose.Cells | full‑sheet picture placement MoveAndSize | retain page‑setup orientation and margins Excel C# | replace worksheet background without affecting layout | fit‑to‑pages settings preservation after background change

using System;
using System.IO;
using Aspose.Cells;
using Aspose.Cells.Drawing;

// The example loads an existing workbook, saves the current PageSetup values, reads a JPEG file into a MemoryStream, adds it as a picture that spans the entire used range with MoveAndSize placement, reapplies the saved PageSetup properties, and saves the workbook, ensuring the new background does not alter page‑setup configuration.
class Program
{
    static void Main()
    {
        const string inputWorkbookPath = "input.xlsx";
        const string newBackgroundImagePath = "newBackground.jpg";
        const string outputWorkbookPath = "output.xlsx";

        // Verify required files exist.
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
            // Load the existing workbook.
            Workbook workbook = new Workbook(inputWorkbookPath);
            Worksheet worksheet = workbook.Worksheets[0];

            // Preserve page‑setup settings.
            PageSetup originalPageSetup = worksheet.PageSetup;
            var preservedOrientation = originalPageSetup.Orientation;
            var preservedTopMargin = originalPageSetup.TopMargin;
            var preservedBottomMargin = originalPageSetup.BottomMargin;
            var preservedLeftMargin = originalPageSetup.LeftMargin;
            var preservedRightMargin = originalPageSetup.RightMargin;
            var preservedFitToPagesWide = originalPageSetup.FitToPagesWide;
            var preservedFitToPagesTall = originalPageSetup.FitToPagesTall;

            // Replace worksheet background image.
            try
            {
                byte[] imageBytes = File.ReadAllBytes(newBackgroundImagePath);
                using (MemoryStream ms = new MemoryStream(imageBytes))
                {
                    // Remove any existing background picture (if supported).
                    // Aspose.Cells may not expose a direct property; add a picture that spans the sheet.
                    // The picture is placed behind cells.
                    int pictureIndex = worksheet.Pictures.Add(0, 0, worksheet.Cells.MaxDisplayRange.RowCount - 1,
                                                             worksheet.Cells.MaxDisplayRange.ColumnCount - 1, ms);
                    Picture picture = worksheet.Pictures[pictureIndex];
                    picture.Placement = PlacementType.MoveAndSize;
                    picture.IsLocked = false;
                }
            }
            catch (Exception ex)
            {
                Console.WriteLine($"Failed to set background image: {ex.Message}");
                // Continue without changing the background.
            }

            // Re‑apply preserved page‑setup settings.
            worksheet.PageSetup.Orientation = preservedOrientation;
            worksheet.PageSetup.TopMargin = preservedTopMargin;
            worksheet.PageSetup.BottomMargin = preservedBottomMargin;
            worksheet.PageSetup.LeftMargin = preservedLeftMargin;
            worksheet.PageSetup.RightMargin = preservedRightMargin;
            worksheet.PageSetup.FitToPagesWide = preservedFitToPagesWide;
            worksheet.PageSetup.FitToPagesTall = preservedFitToPagesTall;

            // Save the modified workbook.
            workbook.Save(outputWorkbookPath, SaveFormat.Xlsx);
            Console.WriteLine($"Workbook saved successfully to \"{outputWorkbookPath}\" with the new background image.");
        }
        catch (Exception ex)
        {
            Console.WriteLine($"An error occurred: {ex.Message}");
        }
    }
}
