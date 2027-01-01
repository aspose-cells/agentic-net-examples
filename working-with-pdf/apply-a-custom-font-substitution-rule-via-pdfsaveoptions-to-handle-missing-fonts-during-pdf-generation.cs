using System;
using System.IO;
using Aspose.Cells;
using Aspose.Cells.Rendering;

namespace AsposeCellsPdfFontSubstitutionDemo
{
    // Custom warning callback to display any warnings (e.g., font substitution warnings)
    class RenderingWarningCallback : IWarningCallback
    {
        public void Warning(WarningInfo warningInfo)
        {
            // Use the non‑obsolete Type property
            Console.WriteLine($"[Warning] Type: {warningInfo.Type}, Description: {warningInfo.Description}");
        }
    }

    class Program
    {
        static void Main(string[] args)
        {
            try
            {
                // -----------------------------------------------------------------
                // 1. Create a new workbook and add some data
                // -----------------------------------------------------------------
                Workbook workbook = new Workbook();
                Worksheet sheet = workbook.Worksheets[0];
                Cells cells = sheet.Cells;

                // Put some text into a cell
                cells["A1"].PutValue("This text uses a missing font.");

                // -----------------------------------------------------------------
                // 2. Apply a style that references a font that does NOT exist on the system
                // -----------------------------------------------------------------
                Style style = workbook.CreateStyle();
                style.Font.Name = "NonExistentFont";   // Intentionally wrong font name
                style.Font.Size = 14;
                style.Font.IsBold = true;
                cells["A1"].SetStyle(style);

                // -----------------------------------------------------------------
                // 3. Configure PDF save options with a default font substitution
                // -----------------------------------------------------------------
                PdfSaveOptions pdfOptions = new PdfSaveOptions
                {
                    // When a font is missing, Aspose.Cells will substitute it with this font
                    DefaultFont = "Arial",
                    // Capture any warnings that occur during rendering
                    WarningCallback = new RenderingWarningCallback()
                };

                // -----------------------------------------------------------------
                // 4. Save the workbook as PDF using the configured options
                // -----------------------------------------------------------------
                string outputPath = "MissingFontSubstituted.pdf";

                // Ensure the output directory exists (if a directory part is present)
                string outputDir = Path.GetDirectoryName(Path.GetFullPath(outputPath));
                if (!string.IsNullOrEmpty(outputDir) && !Directory.Exists(outputDir))
                {
                    Directory.CreateDirectory(outputDir);
                }

                // Save the workbook to PDF
                workbook.Save(outputPath, pdfOptions);

                Console.WriteLine($"PDF successfully saved to '{outputPath}'.");
                Console.WriteLine("If the original font was missing, it has been substituted with Arial.");
            }
            catch (Exception ex)
            {
                // Any unexpected errors are reported here
                Console.WriteLine("An error occurred during PDF generation:");
                Console.WriteLine(ex.Message);
                Console.WriteLine(ex.StackTrace);
            }
        }
    }
}