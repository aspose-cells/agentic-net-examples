using System;
using System.IO;
using Aspose.Cells;
using Aspose.Cells.Rendering;

namespace FitToPagesTallExample
{
    class Program
    {
        static void Main(string[] args)
        {
            // Path to the output PDF
            string outputPdfPath = "MultiSheetOutput.pdf";

            // Create a new workbook with multiple worksheets for demonstration
            Workbook workbook = new Workbook();

            // Add sample data to each worksheet and configure page setup
            for (int i = 0; i < 3; i++)
            {
                Worksheet sheet;

                if (i == 0)
                {
                    // The first worksheet already exists
                    sheet = workbook.Worksheets[0];
                }
                else
                {
                    // Add a new worksheet and retrieve it by the returned index
                    int newIndex = workbook.Worksheets.Add();
                    sheet = workbook.Worksheets[newIndex];
                }

                // Give the sheet a meaningful name
                sheet.Name = $"Sheet{i + 1}";

                // Populate some sample data
                for (int row = 0; row < 50; row++)
                {
                    for (int col = 0; col < 10; col++)
                    {
                        sheet.Cells[row, col].PutValue($"R{row + 1}C{col + 1}");
                    }
                }

                // Configure page setup:
                // Keep FitToPagesWide unchanged (default 0 = automatic)
                // Set FitToPagesTall = 1 to force each sheet to fit into a single page vertically
                sheet.PageSetup.FitToPagesTall = 1;
                // FitToPagesWide remains whatever it was (0 means auto‑fit based on content)
            }

            // Prepare PDF save options
            PdfSaveOptions pdfOptions = new PdfSaveOptions
            {
                // Ensure that all worksheets are merged into a single PDF document
                OnePagePerSheet = false
                // No additional scaling options are set; the worksheet's page setup is used
            };

            try
            {
                // Save the workbook as a multi‑sheet PDF with the specified options
                workbook.Save(outputPdfPath, pdfOptions);
                Console.WriteLine($"PDF successfully saved to '{outputPdfPath}'.");
            }
            catch (Exception ex)
            {
                Console.WriteLine("An error occurred while saving the PDF:");
                Console.WriteLine(ex.Message);
            }
        }
    }
}