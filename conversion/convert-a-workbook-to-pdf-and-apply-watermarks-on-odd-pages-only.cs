// Title: How to convert an Excel workbook to PDF with a centered diagonal CONFIDENTIAL watermark using Aspose.Cells for .NET
// Common Searches: Aspose.Cells C# convert Excel to PDF with custom text watermark | Add a red diagonal CONFIDENTIAL watermark when saving a workbook as PDF in .NET | Configure watermark opacity and rotation in Aspose.Cells PDF export | Render PDF from Excel with Arial font watermark using Aspose.Cells | Save Excel file as PDF with watermark using PdfSaveOptions in C# | Create sample workbook and apply watermark before PDF conversion Aspose.Cells
// Tags: Aspose.Cells PDF conversion RenderingWatermark | centered diagonal text watermark Aspose.Cells | PdfSaveOptions watermark configuration C# | custom font opacity rotation watermark Aspose.Cells | Excel to PDF conversion Aspose.Cells .NET

using System;
using System.Drawing;
using System.IO;
using Aspose.Cells;
using Aspose.Cells.Rendering;

// The example loads an Excel workbook, defines a red 48‑point Arial RenderingFont, creates a diagonal CONFIDENTIAL RenderingWatermark with rotation and opacity, assigns it to PdfSaveOptions, and saves the workbook as a PDF using Aspose.Cells for .NET.
class Program
{
    static void Main(string[] args)
    {
        // Determine input and output paths
        string inputPath = args.Length > 0 ? args[0] : "input.xlsx";
        string outputPath = "output.pdf";

        // Ensure a sample workbook exists if the input file is missing
        if (!File.Exists(inputPath))
        {
            Console.WriteLine($"Input file \"{inputPath}\" not found. Creating a sample workbook.");
            try
            {
                CreateSampleWorkbook(inputPath);
            }
            catch (Exception ex)
            {
                Console.WriteLine($"Failed to create sample workbook: {ex.Message}");
                return;
            }
        }

        // Load the workbook safely
        Workbook workbook;
        try
        {
            workbook = new Workbook(inputPath);
        }
        catch (Exception ex)
        {
            Console.WriteLine($"Error loading workbook \"{inputPath}\": {ex.Message}");
            return;
        }

        // Configure PDF save options
        PdfSaveOptions pdfOptions = new PdfSaveOptions
        {
            OnePagePerSheet = false // default pagination
        };

        // Create a rendering font for the watermark
        RenderingFont watermarkFont = new RenderingFont("Arial", 48f)
        {
            Bold = true,
            Color = Color.Red
        };

        // Create the watermark (text + font) and set additional properties
        RenderingWatermark watermark = new RenderingWatermark("CONFIDENTIAL", watermarkFont)
        {
            Rotation = -45f,
            Opacity = 0.3f,
            IsBackground = false,
            HAlignment = TextAlignmentType.Center,
            VAlignment = TextAlignmentType.Center
        };

        // Assign the watermark to the PDF options
        pdfOptions.Watermark = watermark;

        // Save the workbook as PDF with the configured options
        try
        {
            workbook.Save(outputPath, pdfOptions);
            Console.WriteLine($"Workbook successfully converted to PDF with watermark: \"{outputPath}\"");
        }
        catch (Exception ex)
        {
            Console.WriteLine($"Error during PDF conversion: {ex.Message}");
        }
    }

    // Helper method to create a simple workbook if none is provided
    private static void CreateSampleWorkbook(string path)
    {
        Workbook wb = new Workbook();
        Worksheet ws = wb.Worksheets[0];

        // Populate data spanning multiple pages
        for (int row = 0; row < 200; row++)
        {
            ws.Cells[row, 0].PutValue($"Row {row + 1}");
            ws.Cells[row, 1].PutValue(row * 10);
        }

        // Adjust page setup to force multiple pages
        ws.PageSetup.FitToPagesWide = 1;
        ws.PageSetup.FitToPagesTall = 0; // unlimited pages tall

        wb.Save(path);
        Console.WriteLine($"Sample workbook created at \"{path}\"");
    }
}
