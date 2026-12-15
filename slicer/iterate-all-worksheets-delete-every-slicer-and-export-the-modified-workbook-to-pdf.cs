// Title: Remove all slicers from every worksheet and export the workbook to PDF using Aspose.Cells for .NET (C#)
// Common Searches: C# Aspose.Cells delete all slicers in an Excel workbook before saving as PDF | how to clear slicer collection for each worksheet using Aspose.Cells .NET | export Excel to PDF after removing slicers with Aspose.Cells in C# | iterate through worksheets and remove slicers programmatically Aspose.Cells | Aspose.Cells PDF conversion without slicers in C#
// Tags: remove slicers Aspose.Cells C# | clear worksheet slicer collection Aspose.Cells | save workbook as PDF Aspose.Cells | loop through worksheets Aspose.Cells | slicer cleanup prior to PDF export

using System;
using System.IO;
using Aspose.Cells;
using Aspose.Cells.Drawing;
using Aspose.Cells.Rendering;

// Loads an Excel file (or creates a new workbook if missing), iterates over each worksheet to clear its SlicerCollection, then saves the modified workbook as a PDF using PdfSaveOptions, with basic error handling and console output.
class Program
{
    static void Main(string[] args)
    {
        // Input and output file paths can be supplied via command‑line arguments.
        // If not provided, defaults are used.
        string inputPath = args.Length > 0 ? args[0] : "input.xlsx";
        string outputPath = args.Length > 1 ? args[1] : "output.pdf";

        // Verify that the input file exists before attempting to load it.
        if (!File.Exists(inputPath))
        {
            Console.WriteLine($"Input file \"{inputPath}\" not found. Creating a new empty workbook.");
        }

        Workbook workbook;
        try
        {
            workbook = File.Exists(inputPath) ? new Workbook(inputPath) : new Workbook();
        }
        catch (Exception ex)
        {
            Console.WriteLine($"Error loading workbook \"{inputPath}\": {ex.Message}");
            return;
        }

        // Iterate through all worksheets and delete every slicer.
        foreach (Worksheet sheet in workbook.Worksheets)
        {
            // The Slicers property returns a SlicerCollection.
            var slicers = sheet.Slicers;
            if (slicers != null && slicers.Count > 0)
            {
                // Clear all slicers from the worksheet.
                slicers.Clear();
                Console.WriteLine($"All slicers removed from worksheet \"{sheet.Name}\".");
            }
        }

        // Prepare PDF save options.
        PdfSaveOptions pdfOptions = new PdfSaveOptions();

        // Save the modified workbook as PDF.
        try
        {
            workbook.Save(outputPath, pdfOptions);
            Console.WriteLine($"Workbook successfully saved as PDF to \"{outputPath}\".");
        }
        catch (Exception ex)
        {
            Console.WriteLine($"Error saving PDF \"{outputPath}\": {ex.Message}");
        }
    }
}
