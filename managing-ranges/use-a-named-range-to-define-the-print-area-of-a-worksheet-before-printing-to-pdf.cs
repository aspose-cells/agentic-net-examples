// Title: How to define a named range as the worksheet print area and export to PDF using Aspose.Cells for .NET (C#)
// Common Searches: Aspose.Cells C# set print area using a named range before saving as PDF | C# assign a named range to Worksheet.PageSetup.PrintArea in Aspose.Cells | Export only a specific range of an Excel sheet to PDF with Aspose.Cells .NET | Create a global named range and use it as the print area in an Aspose.Cells workbook | Configure PdfSaveOptions for one page per sheet when converting to PDF in C#
// Tags: named range print area Aspose.Cells | worksheet PageSetup.PrintArea C# | export specific range to PDF Aspose.Cells | PdfSaveOptions one page per sheet C# | global named range definition Aspose.Cells

using System;
using System.IO;
using Aspose.Cells;
using Aspose.Cells.Rendering;

// The example creates a new workbook, fills cells with sample data, defines a global named range (MyPrintArea) that refers to A1:E20, assigns that range to the worksheet's PageSetup.PrintArea, sets portrait orientation and fit‑to‑page options, and then saves the workbook as a PDF using PdfSaveOptions with OnePagePerSheet enabled.
class Program
{
    static void Main()
    {
        try
        {
            // -----------------------------------------------------------------
            // 1. Create a new workbook and get the first worksheet.
            // -----------------------------------------------------------------
            Workbook workbook = new Workbook();
            Worksheet worksheet = workbook.Worksheets[0];
            worksheet.Name = "DataSheet";

            // -----------------------------------------------------------------
            // 2. Populate the worksheet with sample data.
            // -----------------------------------------------------------------
            for (int row = 0; row < 30; row++)
            {
                for (int col = 0; col < 5; col++)
                {
                    worksheet.Cells[row, col].PutValue($"R{row + 1}C{col + 1}");
                }
            }

            // -----------------------------------------------------------------
            // 3. Define a named range that will be used as the print area.
            // -----------------------------------------------------------------
            const string namedRange = "MyPrintArea";
            const string rangeReference = "A1:E20"; // Cells A1 through E20

            // Add the named range to the workbook (global scope)
            // Use the overload that adds the name first, then set its RefersTo property.
            int nameIndex = workbook.Worksheets.Names.Add(namedRange);
            Name name = workbook.Worksheets.Names[nameIndex];
            name.RefersTo = $"='{worksheet.Name}'!{rangeReference}";

            // -----------------------------------------------------------------
            // 4. Assign the named range to the worksheet's print area.
            // -----------------------------------------------------------------
            worksheet.PageSetup.PrintArea = rangeReference;

            // Optional: adjust additional page‑setup settings.
            worksheet.PageSetup.Orientation = PageOrientationType.Portrait;
            worksheet.PageSetup.FitToPagesWide = 1;
            worksheet.PageSetup.FitToPagesTall = 1;

            // -----------------------------------------------------------------
            // 5. Save the workbook as a PDF using PdfSaveOptions.
            // -----------------------------------------------------------------
            const string outputPdf = "PrintAreaDemo.pdf";

            // Ensure the output directory exists (if a directory is specified)
            string outputDir = Path.GetDirectoryName(Path.GetFullPath(outputPdf));
            if (!string.IsNullOrEmpty(outputDir) && !Directory.Exists(outputDir))
            {
                Directory.CreateDirectory(outputDir);
            }

            PdfSaveOptions pdfOptions = new PdfSaveOptions
            {
                OnePagePerSheet = true
            };

            workbook.Save(outputPdf, pdfOptions);

            Console.WriteLine($"PDF successfully created at '{outputPdf}'.");
            Console.WriteLine($"Print area set to named range '{namedRange}' ({rangeReference}).");
        }
        catch (Exception ex)
        {
            Console.Error.WriteLine($"An error occurred: {ex.Message}");
        }
    }
}
