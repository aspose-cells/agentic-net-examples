using System;
using System.IO;
using Aspose.Cells;
using Aspose.Cells.Rendering;

namespace VerifyOnePagePerSheetPdf
{
    class Program
    {
        static void Main(string[] args)
        {
            // Path for the generated PDF file
            const string pdfPath = "OnePagePerSheetDemo.pdf";

            try
            {
                // ------------------------------------------------------------
                // 1. Create a workbook with multiple worksheets and fill data
                // ------------------------------------------------------------
                Workbook workbook = new Workbook();

                // Start with a clean worksheet collection
                workbook.Worksheets.Clear();

                // Add three worksheets and populate them
                for (int i = 0; i < 3; i++)
                {
                    Worksheet ws = workbook.Worksheets[workbook.Worksheets.Add()];
                    ws.Name = $"Sheet{i + 1}";

                    // Fill each sheet with enough rows to normally span several pages
                    for (int row = 0; row < 200; row++)
                    {
                        ws.Cells[row, 0].PutValue($"Sheet{i + 1} - Row {row + 1}");
                    }
                }

                // ------------------------------------------------------------
                // 2. Configure PDF save options with OnePagePerSheet = true
                // ------------------------------------------------------------
                PdfSaveOptions pdfOptions = new PdfSaveOptions
                {
                    OnePagePerSheet = true,               // key option
                    Compliance = PdfCompliance.PdfA1b    // optional, just to show usage
                };

                // Save the workbook to PDF using the configured options
                workbook.Save(pdfPath, pdfOptions);
                Console.WriteLine($"Workbook saved to PDF: {pdfPath}");

                // ------------------------------------------------------------
                // 3. Parse the generated PDF and count its pages (simple text scan)
                // ------------------------------------------------------------
                int pdfPageCount = 0;
                if (File.Exists(pdfPath))
                {
                    try
                    {
                        // Read the PDF as text and count occurrences of "/Type /Page"
                        string pdfContent = File.ReadAllText(pdfPath);
                        const string marker = "/Type /Page";
                        int index = 0;
                        while ((index = pdfContent.IndexOf(marker, index, StringComparison.Ordinal)) != -1)
                        {
                            pdfPageCount++;
                            index += marker.Length;
                        }
                    }
                    catch (Exception parseEx)
                    {
                        Console.WriteLine("Error while parsing PDF for page count:");
                        Console.WriteLine(parseEx.Message);
                    }
                }
                else
                {
                    Console.WriteLine($"PDF file not found at path: {pdfPath}");
                }

                // ------------------------------------------------------------
                // 4. Verify that the page count matches the worksheet count
                // ------------------------------------------------------------
                int worksheetCount = workbook.Worksheets.Count;

                Console.WriteLine($"Number of worksheets   : {worksheetCount}");
                Console.WriteLine($"Number of PDF pages    : {pdfPageCount}");

                if (pdfPageCount == worksheetCount)
                {
                    Console.WriteLine("Verification succeeded: exactly one PDF page per worksheet.");
                }
                else
                {
                    Console.WriteLine("Verification FAILED: page count does not match worksheet count.");
                    Console.WriteLine($"Expected {worksheetCount} pages, but found {pdfPageCount} pages.");
                }
            }
            catch (Exception ex)
            {
                Console.WriteLine("An error occurred during processing:");
                Console.WriteLine(ex.Message);
                Console.WriteLine(ex.StackTrace);
            }
        }
    }
}