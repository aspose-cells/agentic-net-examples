// Title: How to convert an Excel workbook to a high‑quality XPS file for printing using Aspose.Cells in C#
// Common Searches: C# Aspose.Cells save workbook as XPS with one page per sheet | Set XpsSaveOptions for high‑resolution printing in Aspose.Cells .NET | Convert .xlsx to XPS using Aspose.Cells and preserve gridlines | Configure default font and font compatibility when exporting Excel to XPS with Aspose.Cells | Aspose.Cells XpsSaveOptions AllColumnsInOnePagePerSheet example
// Tags: Aspose.Cells XPS export options | C# Excel to XPS conversion | single page per worksheet XPS | gridline style XPS rendering | default font handling Aspose.Cells

using System;
using Aspose.Cells;
using Aspose.Cells.Rendering;

// The C# program loads an existing .xlsx workbook (or creates a sample workbook in memory), configures XpsSaveOptions—including one‑page‑per‑sheet, all‑columns‑in‑one‑page, default font, font compatibility checks, and dotted gridlines—to generate a high‑quality XPS document suitable for printing, then saves the file and reports any errors.
class Program
{
    static void Main()
    {
        try
        {
            // Path to an optional source workbook. If the file does not exist,
            // a simple workbook will be created in memory.
            string inputPath = "input.xlsx";
            Workbook workbook;

            if (System.IO.File.Exists(inputPath))
            {
                workbook = new Workbook(inputPath);
                Console.WriteLine($"Loaded workbook from \"{inputPath}\".");
            }
            else
            {
                workbook = new Workbook();
                Worksheet sheet = workbook.Worksheets[0];
                sheet.Name = "Sample";

                // Populate some sample data
                sheet.Cells["A1"].PutValue("Product");
                sheet.Cells["B1"].PutValue("Price");
                sheet.Cells["A2"].PutValue("Apple");
                sheet.Cells["B2"].PutValue(1.20);
                sheet.Cells["A3"].PutValue("Orange");
                sheet.Cells["B3"].PutValue(0.80);

                Console.WriteLine("Created a sample workbook in memory.");
            }

            // Configure XPS save options for high‑quality printing
            XpsSaveOptions saveOptions = new XpsSaveOptions
            {
                // Print each worksheet on a single page (helps maintain layout)
                OnePagePerSheet = true,

                // Keep all columns of a sheet on one page if possible
                AllColumnsInOnePagePerSheet = true,

                // Use a common font that is likely to be available on the target system
                DefaultFont = "Arial",

                // Enable font compatibility checks to avoid missing‑glyph issues
                CheckFontCompatibility = true,

                // If a cell's font is missing, fall back to the workbook's default font
                CheckWorkbookDefaultFont = true,

                // Do not silently ignore errors – let them surface
                IgnoreError = false,

                // Do not generate blank pages when a sheet has nothing to print
                OutputBlankPageWhenNothingToPrint = false,

                // Use default printing page type (can be changed to FitSheet, etc.)
                PrintingPageType = PrintingPageType.Default,

                // Render gridlines as dotted lines for clearer visual separation
                GridlineType = GridlineType.Dotted,

                // Default text crossing handling
                TextCrossType = TextCrossType.Default,

                // Set the default edit language (affects text shaping)
                DefaultEditLanguage = DefaultEditLanguage.English,

                // Export all worksheets
                SheetSet = SheetSet.All
            };

            // Destination XPS file
            string outputPath = "output.xps";

            // Perform the conversion
            workbook.Save(outputPath, saveOptions);
            Console.WriteLine($"Workbook successfully saved as XPS to \"{outputPath}\".");
        }
        catch (Exception ex)
        {
            Console.Error.WriteLine("An error occurred while converting the workbook to XPS:");
            Console.Error.WriteLine(ex.Message);
            Console.Error.WriteLine(ex.StackTrace);
        }
    }
}
