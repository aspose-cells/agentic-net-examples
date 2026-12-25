using System;
using System.IO;
using Aspose.Cells;
using Aspose.Cells.Rendering;

class Program
{
    static void Main(string[] args)
    {
        // ------------------------------------------------------------
        // 1. Validate input arguments
        // ------------------------------------------------------------
        if (args.Length == 0)
        {
            Console.WriteLine("Usage: Program.exe <input_excel_file>");
            return;
        }

        string inputPath = args[0];
        if (!File.Exists(inputPath))
        {
            Console.WriteLine($"Error: File \"{inputPath}\" does not exist.");
            return;
        }

        // ------------------------------------------------------------
        // 2. Load workbook
        // ------------------------------------------------------------
        Workbook workbook;
        try
        {
            workbook = new Workbook(inputPath);
        }
        catch (Exception ex)
        {
            Console.WriteLine($"Failed to load workbook: {ex.Message}");
            return;
        }

        // ------------------------------------------------------------
        // 3. Apply custom sizes (column width, row height, page setup)
        // ------------------------------------------------------------
        foreach (Worksheet sheet in workbook.Worksheets)
        {
            // Set custom column widths (in characters)
            sheet.Cells.SetColumnWidth(0, 20); // Column A
            sheet.Cells.SetColumnWidth(1, 30); // Column B
            sheet.Cells.SetColumnWidth(2, 15); // Column C

            // Set custom row heights (in points)
            for (int row = 0; row < 5; row++)
                sheet.Cells.SetRowHeight(row, 25);

            // Page setup: landscape, A4, 1‑inch margins
            sheet.PageSetup.Orientation = PageOrientationType.Landscape;
            sheet.PageSetup.PaperSize = PaperSizeType.PaperA4;
            sheet.PageSetup.LeftMargin = 1.0;
            sheet.PageSetup.RightMargin = 1.0;
            sheet.PageSetup.TopMargin = 1.0;
            sheet.PageSetup.BottomMargin = 1.0;
        }

        // ------------------------------------------------------------
        // 4. Save the whole workbook as PDF (optional, for reference)
        // ------------------------------------------------------------
        string pdfOutput = Path.Combine(Path.GetDirectoryName(inputPath) ?? string.Empty, "Workbook_Output.pdf");
        try
        {
            var pdfOptions = new PdfSaveOptions
            {
                OnePagePerSheet = true,
                Compliance = Aspose.Cells.Rendering.PdfCompliance.PdfA1b
            };
            workbook.Save(pdfOutput, pdfOptions);
            Console.WriteLine($"Workbook saved as PDF: {pdfOutput}");
        }
        catch (Exception ex)
        {
            Console.WriteLine($"Failed to save PDF: {ex.Message}");
        }

        // ------------------------------------------------------------
        // 5. Generate thumbnail image for each worksheet
        // ------------------------------------------------------------
        string thumbFolder = Path.Combine(Path.GetDirectoryName(inputPath) ?? string.Empty, "Thumbnails");
        try
        {
            Directory.CreateDirectory(thumbFolder);
        }
        catch (Exception ex)
        {
            Console.WriteLine($"Failed to create thumbnail folder: {ex.Message}");
            return;
        }

        foreach (Worksheet sheet in workbook.Worksheets)
        {
            try
            {
                // Rendering options for thumbnail (PNG will be inferred from file extension)
                var imgOptions = new ImageOrPrintOptions
                {
                    OnePagePerSheet = true
                };

                // Render the worksheet to an image file
                var renderer = new SheetRender(sheet, imgOptions);
                string thumbPath = Path.Combine(thumbFolder, $"{sheet.Name}_Thumbnail.png");
                renderer.ToImage(0, thumbPath);
                Console.WriteLine($"Thumbnail created: {thumbPath}");
            }
            catch (Exception ex)
            {
                Console.WriteLine($"Failed to create thumbnail for sheet \"{sheet.Name}\": {ex.Message}");
            }
        }

        Console.WriteLine("Processing completed.");
    }
}