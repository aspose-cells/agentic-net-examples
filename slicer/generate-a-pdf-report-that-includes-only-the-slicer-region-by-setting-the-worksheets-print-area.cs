// Title: Create a PDF that includes only the slicer area by setting the worksheet print area with Aspose.Cells for .NET (C#)
// Common Searches: C# Aspose.Cells set worksheet print area to slicer bounds before PDF export | How to export only the slicer region of an Excel sheet to PDF using Aspose.Cells | Aspose.Cells retrieve slicer shape coordinates to define print area in .NET | Generate a single‑page PDF of a slicer only with PdfSaveOptions in C# | Save Excel slicer as PDF by limiting print area with Aspose.Cells API
// Tags: set worksheet print area to slicer bounds Aspose.Cells | export slicer region as PDF C# | retrieve slicer shape coordinates Aspose.Cells | PdfSaveOptions one page per sheet | slicer shape position Excel to cell range

using System;
using System.IO;
using Aspose.Cells;
using Aspose.Cells.Slicers;
using Aspose.Cells.Drawing;
using Aspose.Cells.Rendering;

namespace SlicerPdfReport
{
    // The example loads an Excel workbook, locates the first slicer, obtains its shape to calculate the enclosing cell range, sets the worksheet's print area to that range, and then saves the sheet as a single‑page PDF using Aspose.Cells PdfSaveOptions.
    class Program
    {
        static void Main(string[] args)
        {
            const string inputFile = "input.xlsx";
            const string outputFile = "SlicerOnlyReport.pdf";

            try
            {
                // Verify that the input file exists.
                if (!File.Exists(inputFile))
                {
                    Console.Error.WriteLine($"Error: Input file \"{inputFile}\" not found.");
                    return;
                }

                // Load the workbook.
                Workbook workbook = new Workbook(inputFile);
                Worksheet worksheet = workbook.Worksheets[0];

                // Ensure the worksheet contains slicers.
                if (worksheet.Slicers == null || worksheet.Slicers.Count == 0)
                {
                    Console.Error.WriteLine("Error: No slicers found on the first worksheet.");
                    return;
                }

                // Get the first slicer.
                Slicer slicer = worksheet.Slicers[0];

                // Retrieve the underlying shape (which shares the same name) to obtain its position.
                Shape slicerShape = worksheet.Shapes[slicer.Name];
                if (slicerShape == null)
                {
                    Console.Error.WriteLine("Error: Unable to locate the shape for the slicer.");
                    return;
                }

                // Determine the cell range that encloses the slicer using shape position properties.
                int topRow = slicerShape.UpperLeftRow;
                int bottomRow = slicerShape.LowerRightRow;
                int leftColumn = slicerShape.UpperLeftColumn;
                int rightColumn = slicerShape.LowerRightColumn;

                // Convert the row/column indexes to an A1 style address.
                string startCell = CellsHelper.CellIndexToName(topRow, leftColumn);
                string endCell = CellsHelper.CellIndexToName(bottomRow, rightColumn);
                string printArea = $"{startCell}:{endCell}";

                // Set the worksheet's print area to the slicer region only.
                worksheet.PageSetup.PrintArea = printArea;
                Console.WriteLine($"Print area set to: {printArea}");

                // Prepare PDF save options.
                PdfSaveOptions pdfOptions = new PdfSaveOptions
                {
                    OnePagePerSheet = true
                };

                // Save the workbook as PDF.
                workbook.Save(outputFile, pdfOptions);
                Console.WriteLine($"PDF report generated successfully: {outputFile}");
            }
            catch (Exception ex)
            {
                Console.Error.WriteLine("An unexpected error occurred:");
                Console.Error.WriteLine(ex.Message);
                Console.Error.WriteLine(ex.StackTrace);
            }
        }
    }
}
