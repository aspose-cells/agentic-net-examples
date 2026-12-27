using System;
using System.IO;
using Aspose.Cells;

namespace AsposeCellsPdfMarginExample
{
    class Program
    {
        static void Main(string[] args)
        {
            // Define input and output file paths
            string inputFile = "input.xlsx";
            string outputFile = "output.pdf";

            try
            {
                Workbook workbook;

                // If the input file does not exist, create a simple workbook for demonstration
                if (!File.Exists(inputFile))
                {
                    Console.WriteLine($"Input file \"{inputFile}\" not found. Creating a sample workbook.");
                    workbook = new Workbook();
                    Worksheet sheet = workbook.Worksheets[0];
                    sheet.Name = "Sample";
                    sheet.Cells["A1"].PutValue("Aspose.Cells PDF Margin Demo");
                    sheet.Cells["A2"].PutValue("This PDF will have 0.5 inch margins on all sides.");
                    workbook.Save(inputFile, SaveFormat.Xlsx);
                    Console.WriteLine($"Sample workbook saved as \"{inputFile}\".");
                }
                else
                {
                    // Load the existing workbook
                    workbook = new Workbook(inputFile);
                }

                // Set 0.5 inch margins (72 points = 1 inch)
                const double marginInPoints = 0.5 * 72.0;
                foreach (Worksheet ws in workbook.Worksheets)
                {
                    ws.PageSetup.TopMargin = marginInPoints;
                    ws.PageSetup.BottomMargin = marginInPoints;
                    ws.PageSetup.LeftMargin = marginInPoints;
                    ws.PageSetup.RightMargin = marginInPoints;
                }

                // Configure PDF save options (no margin property needed)
                PdfSaveOptions pdfOptions = new PdfSaveOptions();

                // Save the workbook as PDF using the configured options
                workbook.Save(outputFile, pdfOptions);
                Console.WriteLine($"PDF successfully saved with custom margins to \"{outputFile}\".");
            }
            catch (Exception ex)
            {
                Console.WriteLine("An error occurred while processing the workbook:");
                Console.WriteLine(ex.Message);
            }
        }
    }
}