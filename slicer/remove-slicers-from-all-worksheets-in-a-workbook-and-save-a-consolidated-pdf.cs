// Title: Remove all slicers from every worksheet in an Excel file and export the workbook as a single PDF using Aspose.Cells for .NET
// Common Searches: C# code to delete slicers from all worksheets with Aspose.Cells before PDF conversion | How to clear slicer collections in an Excel workbook using Aspose.Cells .NET | Export Excel workbook to one PDF after removing slicers with Aspose.Cells | Programmatically remove slicers and generate a consolidated PDF in C# Aspose.Cells | Aspose.Cells remove slicers from each sheet and save as PDF
// Tags: Aspose.Cells slicer collection clear | PdfSaveOptions SheetSet.All configuration | C# loop through worksheets Aspose.Cells | consolidated PDF generation Aspose.Cells | programmatic slicer handling Aspose.Cells

using System;
using Aspose.Cells;
using Aspose.Cells.Rendering;

namespace RemoveSlicersAndSavePdf
{
    // The example loads an Excel workbook, iterates over each worksheet to clear any slicer collections via the Slicers property, and then saves the entire workbook as a single PDF using PdfSaveOptions with SheetSet.All.
    class Program
    {
        static void Main(string[] args)
        {
            // Determine input and output file paths.
            // Usage: RemoveSlicersAndSavePdf.exe <inputWorkbook> <outputPdf>
            string inputPath = args.Length > 0 ? args[0] : "input.xlsx";
            string outputPath = args.Length > 1 ? args[1] : "output.pdf";

            try
            {
                // Load the workbook.
                Workbook workbook = new Workbook(inputPath);
                Console.WriteLine($"Loaded workbook: {inputPath}");

                // Iterate through all worksheets and remove any slicers present.
                foreach (Worksheet sheet in workbook.Worksheets)
                {
                    // The Slicers collection may be null for very old versions; guard against it.
                    var slicerCollection = sheet.Slicers;
                    if (slicerCollection != null && slicerCollection.Count > 0)
                    {
                        Console.WriteLine($"Removing {slicerCollection.Count} slicer(s) from sheet \"{sheet.Name}\".");
                        slicerCollection.Clear(); // Removes all slicers from this worksheet.
                    }
                }

                // Prepare PDF save options. Using default options is sufficient for a consolidated PDF.
                PdfSaveOptions pdfOptions = new PdfSaveOptions
                {
                    // Ensure all sheets are included (default is Visible sheets, but we want every sheet).
                    SheetSet = SheetSet.All
                };

                // Save the workbook as a single PDF file.
                workbook.Save(outputPath, pdfOptions);
                Console.WriteLine($"Workbook saved as consolidated PDF: {outputPath}");
            }
            catch (Exception ex)
            {
                Console.Error.WriteLine("An error occurred while processing the workbook:");
                Console.Error.WriteLine(ex.Message);
                Console.Error.WriteLine(ex.StackTrace);
            }
        }
    }
}
