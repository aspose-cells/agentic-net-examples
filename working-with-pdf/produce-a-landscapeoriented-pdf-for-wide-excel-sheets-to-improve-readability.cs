// Title: Generate a landscape-oriented PDF from wide Excel worksheets with Aspose.Cells for .NET (C#)
// Common Searches: how to set Excel worksheet orientation to landscape when saving as PDF using Aspose.Cells C# | Aspose.Cells fit worksheet width to a single PDF page C# example | convert wide Excel sheet to landscape PDF with page setup in .NET | PdfSaveOptions FitToPagesWide = 1 Aspose.Cells C# tutorial | save each Excel worksheet on multiple PDF pages while keeping landscape orientation Aspose.Cells
// Tags: Aspose.Cells landscape PDF generation | worksheet page setup orientation C# | fit worksheet width to one PDF page Aspose.Cells | PdfSaveOptions FitToPagesWide configuration | Excel to PDF conversion .NET

using System;
using System.IO;
using Aspose.Cells;
using Aspose.Cells.Rendering;

namespace LandscapePdfGenerator
{
    // The sample loads an Excel workbook, sets each worksheet's PageSetup to Landscape, fits the sheet width to a single page (FitToPagesWide = 1) with unlimited height, configures PdfSaveOptions, and saves the result as a PDF using Aspose.Cells for .NET.
    class Program
    {
        static void Main(string[] args)
        {
            // Determine input and output file paths
            string inputPath = args.Length > 0 ? args[0] : "input.xlsx";
            string outputPath = args.Length > 1 ? args[1] : "output.pdf";

            // Validate input file existence
            if (!File.Exists(inputPath))
            {
                Console.Error.WriteLine($"Error: Input file \"{inputPath}\" does not exist.");
                return;
            }

            try
            {
                // Load the workbook
                Workbook workbook = new Workbook(inputPath);

                // Apply landscape orientation and fit-to-width for each worksheet
                foreach (Worksheet sheet in workbook.Worksheets)
                {
                    // Set page orientation to Landscape
                    sheet.PageSetup.Orientation = PageOrientationType.Landscape;

                    // Fit the entire width of the sheet onto one page
                    sheet.PageSetup.FitToPagesWide = 1;

                    // Allow unlimited pages tall (0 means no restriction)
                    sheet.PageSetup.FitToPagesTall = 0;
                }

                // Configure PDF save options
                PdfSaveOptions pdfOptions = new PdfSaveOptions
                {
                    // Ensure each worksheet is saved on a separate page (optional)
                    OnePagePerSheet = false,

                    // You can set compliance, image quality, etc., if needed
                    // Compliance = PdfCompliance.PdfA1b,
                };

                // Save the workbook as a PDF with the specified options
                workbook.Save(outputPath, pdfOptions);

                Console.WriteLine($"Successfully saved PDF to \"{outputPath}\".");
            }
            catch (Exception ex)
            {
                Console.Error.WriteLine("An error occurred while converting the Excel file to PDF:");
                Console.Error.WriteLine(ex.Message);
                Console.Error.WriteLine(ex.StackTrace);
            }
        }
    }
}
