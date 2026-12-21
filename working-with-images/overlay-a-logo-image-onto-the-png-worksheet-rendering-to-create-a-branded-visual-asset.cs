// Title: Add and scale a logo on an Excel worksheet before rendering it to a high‑resolution PNG with Aspose.Cells for .NET
// Common Searches: c# insert logo into Excel sheet and export as PNG using Aspose.Cells | how to position and resize a picture on a worksheet before rendering to image in .NET | Aspose.Cells scale picture to 20 percent of sheet size and place bottom right | render Excel worksheet to PNG with custom branding image Aspose.Cells | free‑floating picture placement on Excel sheet for image export C#
// Tags: insert picture shape worksheet Aspose.Cells | scale picture relative to sheet dimensions Aspose.Cells | position picture bottom right Excel sheet | render worksheet to high resolution PNG Aspose.Cells | freefloating picture placement Aspose.Cells

using System;
using System.IO;
using Aspose.Cells;
using Aspose.Cells.Rendering;
using Aspose.Cells.Drawing;

namespace WorksheetBranding
{
    // The example loads an Excel workbook, adds a PNG logo as a free‑floating picture, scales it to no more than 20 % of the sheet size, positions it at the bottom‑right corner with a margin, and renders the first worksheet to a 300 dpi PNG image.
    class Program
    {
        // Default paths – can be overridden via command‑line arguments.
        private const string WorkbookPath = "input.xlsx";
        private const string LogoImagePath = "logo.png";
        private const string OutputImagePath = "branded_output.png";

        static void Main(string[] args)
        {
            try
            {
                // Resolve paths from arguments if supplied.
                string workbookPath = WorkbookPath;
                string logoPath = LogoImagePath;
                string outputPath = OutputImagePath;

                if (args.Length >= 1) workbookPath = args[0];
                if (args.Length >= 2) logoPath = args[1];
                if (args.Length >= 3) outputPath = args[2];

                // Validate input files.
                if (!File.Exists(workbookPath))
                {
                    Console.Error.WriteLine($"Error: Workbook file not found at '{workbookPath}'.");
                    return;
                }

                if (!File.Exists(logoPath))
                {
                    Console.Error.WriteLine($"Error: Logo image file not found at '{logoPath}'.");
                    return;
                }

                // Load the workbook.
                Workbook workbook = new Workbook(workbookPath);
                Worksheet sheet = workbook.Worksheets[0];

                // Insert the logo as a picture shape.
                // Position it at the bottom‑right corner of the used range.
                int pictureIndex = sheet.Pictures.Add(0, 0, logoPath);
                Picture picture = sheet.Pictures[pictureIndex];
                picture.Placement = PlacementType.FreeFloating;

                // Scale the picture if it exceeds 20 % of the sheet dimensions.
                const double MaxLogoRatio = 0.20;
                double sheetWidth = sheet.Cells.MaxColumn + 1;   // approximate column count
                double sheetHeight = sheet.Cells.MaxRow + 1;    // approximate row count

                double widthRatio = (double)picture.Width / sheetWidth;
                double heightRatio = (double)picture.Height / sheetHeight;
                double maxRatio = Math.Max(widthRatio, heightRatio);

                if (maxRatio > MaxLogoRatio)
                {
                    double scale = MaxLogoRatio / maxRatio;
                    picture.Width = (int)(picture.Width * scale);
                    picture.Height = (int)(picture.Height * scale);
                }

                // Compute total pixel dimensions of the used range.
                int totalColumns = sheet.Cells.MaxColumn + 1;
                int totalRows = sheet.Cells.MaxRow + 1;
                double totalWidth = 0;
                for (int col = 0; col < totalColumns; col++)
                {
                    totalWidth += sheet.Cells.GetColumnWidthPixel(col);
                }
                double totalHeight = 0;
                for (int row = 0; row < totalRows; row++)
                {
                    totalHeight += sheet.Cells.GetRowHeightPixel(row);
                }

                // Position the picture at the bottom‑right with a small margin.
                const int margin = 10;
                picture.Left = (int)(totalWidth - picture.Width - margin);
                picture.Top = (int)(totalHeight - picture.Height - margin);

                // Configure rendering options for PNG output.
                ImageOrPrintOptions renderOptions = new ImageOrPrintOptions
                {
                    ImageType = Aspose.Cells.Drawing.ImageType.Png,
                    OnePagePerSheet = true,
                    HorizontalResolution = 300,
                    VerticalResolution = 300
                };

                // Render the first page to a PNG file.
                SheetRender sheetRender = new SheetRender(sheet, renderOptions);
                if (sheetRender.PageCount == 0)
                {
                    Console.Error.WriteLine("Error: No pages were rendered from the worksheet.");
                    return;
                }

                sheetRender.ToImage(0, outputPath);
                Console.WriteLine($"Branded worksheet image saved to '{outputPath}'.");
            }
            catch (Exception ex)
            {
                Console.Error.WriteLine($"Unhandled exception: {ex.Message}");
                Console.Error.WriteLine(ex.StackTrace);
            }
        }
    }
}
