using System;
using System.IO;
using Aspose.Cells;
using Aspose.Cells.Rendering;

namespace AsposeCellsPrintAreaToPdf
{
    class Program
    {
        static void Main(string[] args)
        {
            // Validate command‑line arguments
            if (args.Length < 1)
            {
                Console.WriteLine("Usage: AsposeCellsPrintAreaToPdf <inputWorkbookPath> [outputPdfPath]");
                return;
            }

            string inputPath = args[0];
            string outputPath = args.Length >= 2 ? args[1] : "output.pdf";

            // Ensure the input file exists to avoid FileNotFoundException
            if (!File.Exists(inputPath))
            {
                Console.WriteLine($"Error: Input file not found – \"{inputPath}\"");
                return;
            }

            try
            {
                // Load the workbook
                Workbook workbook = new Workbook(inputPath);

                // Work with the first worksheet (modify index if needed)
                Worksheet worksheet = workbook.Worksheets[0];

                // Get the used range (max display range) – this returns an Aspose.Cells.Range object
                Aspose.Cells.Range usedRange = worksheet.Cells.MaxDisplayRange;

                // Build the print area string in A1 style (e.g., "A1:D10")
                string printArea = CellsHelper.CellIndexToName(usedRange.FirstRow, usedRange.FirstColumn) +
                                   ":" +
                                   CellsHelper.CellIndexToName(
                                       usedRange.FirstRow + usedRange.RowCount - 1,
                                       usedRange.FirstColumn + usedRange.ColumnCount - 1);

                // Set the print area for the worksheet
                worksheet.PageSetup.PrintArea = printArea;
                Console.WriteLine($"Print area set to: {printArea}");

                // Optional: fit the print area to a single page
                worksheet.PageSetup.FitToPagesTall = 1;
                worksheet.PageSetup.FitToPagesWide = 1;

                // Configure PDF save options (customize as required)
                PdfSaveOptions pdfOptions = new PdfSaveOptions
                {
                    OnePagePerSheet = true
                };

                // Save the workbook as PDF
                workbook.Save(outputPath, pdfOptions);
                Console.WriteLine($"Workbook saved as PDF to: {outputPath}");
            }
            catch (Exception ex)
            {
                Console.WriteLine("An error occurred while processing the workbook:");
                Console.WriteLine(ex.Message);
                Console.WriteLine(ex.StackTrace);
            }
        }
    }
}