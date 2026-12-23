using System;
using System.IO;
using Aspose.Cells;
using Aspose.Cells.Rendering;
using AsposeRange = Aspose.Cells.Range;

namespace AsposeCellsPdfExport
{
    class Program
    {
        static void Main(string[] args)
        {
            // Define input and output file paths
            string inputFile = "input.xlsx";
            string outputFile = "output.pdf";

            // Verify that the input workbook exists
            if (!File.Exists(inputFile))
            {
                Console.WriteLine($"Error: Input file \"{inputFile}\" does not exist.");
                return;
            }

            try
            {
                // Load the workbook from the specified file
                Workbook workbook = new Workbook(inputFile);

                // Work with the first worksheet (index 0)
                Worksheet sheet = workbook.Worksheets[0];

                // -------------------------------------------------
                // 1. Merge cells M5:N6
                // -------------------------------------------------
                // Create a range covering M5:N6 and merge it
                AsposeRange mergeRange = sheet.Cells.CreateRange("M5", "N6");
                mergeRange.Merge();

                // -------------------------------------------------
                // 2. Apply Accounting number format to the merged cell
                // -------------------------------------------------
                // Accounting format is built‑in style number 164
                Style accountingStyle = sheet.Cells["M5"].GetStyle();
                accountingStyle.Number = 164; // Accounting format
                sheet.Cells["M5"].SetStyle(accountingStyle);

                // -------------------------------------------------
                // 3. Set page margins (values are in points; 1 inch = 72 points)
                // -------------------------------------------------
                // Example: 0.5 inch margins on all sides
                double halfInchInPoints = 0.5 * 72.0;
                sheet.PageSetup.LeftMargin = halfInchInPoints;
                sheet.PageSetup.RightMargin = halfInchInPoints;
                sheet.PageSetup.TopMargin = halfInchInPoints;
                sheet.PageSetup.BottomMargin = halfInchInPoints;

                // -------------------------------------------------
                // 4. Export the worksheet to PDF with the defined options
                // -------------------------------------------------
                PdfSaveOptions pdfOptions = new PdfSaveOptions
                {
                    // Optional: one page per worksheet (set to true if desired)
                    OnePagePerSheet = true
                };

                // Save the workbook as PDF using the options above
                workbook.Save(outputFile, pdfOptions);

                Console.WriteLine($"Workbook successfully converted to PDF: \"{outputFile}\"");
            }
            catch (Exception ex)
            {
                // Output any exception details for troubleshooting
                Console.WriteLine("An error occurred during processing:");
                Console.WriteLine(ex.Message);
                Console.WriteLine(ex.StackTrace);
            }
        }
    }
}