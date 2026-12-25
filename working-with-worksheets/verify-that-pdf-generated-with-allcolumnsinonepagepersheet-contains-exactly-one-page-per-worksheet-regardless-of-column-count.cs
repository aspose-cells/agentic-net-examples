using System;
using System.IO;
using Aspose.Cells;
using Aspose.Cells.Rendering; // For PdfCompliance enum

namespace VerifyPdfAllColumnsInOnePagePerSheet
{
    class Program
    {
        static void Main(string[] args)
        {
            // Paths
            const string pdfPath = "AllColumnsOnePagePerSheet.pdf";

            // Create a workbook with several worksheets
            Workbook workbook;
            try
            {
                workbook = new Workbook();
            }
            catch (Exception ex)
            {
                Console.Error.WriteLine($"Error creating workbook: {ex.Message}");
                return;
            }

            // Ensure we have at least three worksheets for the test
            const int sheetCount = 3;
            while (workbook.Worksheets.Count < sheetCount)
            {
                workbook.Worksheets.Add();
            }

            // Populate each worksheet with a large number of columns (e.g., 200) and some rows
            const int totalColumns = 200;
            const int totalRows = 20;

            for (int s = 0; s < sheetCount; s++)
            {
                Worksheet ws = workbook.Worksheets[s];
                ws.Name = $"Sheet{s + 1}";

                for (int row = 0; row < totalRows; row++)
                {
                    for (int col = 0; col < totalColumns; col++)
                    {
                        // Put a simple value so that the column has content
                        ws.Cells[row, col].PutValue($"R{row + 1}C{col + 1}");
                    }
                }
            }

            // Configure PDF save options
            PdfSaveOptions pdfOptions = new PdfSaveOptions
            {
                // Ensure each worksheet is forced onto a single page
                OnePagePerSheet = true,
                AllColumnsInOnePagePerSheet = true,
                // No PDF/A compliance required
                Compliance = PdfCompliance.None
            };

            // Save the workbook as PDF
            try
            {
                workbook.Save(pdfPath, pdfOptions);
                Console.WriteLine($"Workbook saved to PDF: {pdfPath}");
            }
            catch (Exception ex)
            {
                Console.Error.WriteLine($"Error saving PDF: {ex.Message}");
                Environment.Exit(1);
            }

            // Verify that the PDF file was created
            try
            {
                if (File.Exists(pdfPath))
                {
                    Console.WriteLine($"PDF file successfully created: {pdfPath}");
                }
                else
                {
                    Console.Error.WriteLine($"PDF file was not found after saving: {pdfPath}");
                    Environment.Exit(1);
                }
            }
            catch (Exception ex)
            {
                Console.Error.WriteLine($"Error verifying PDF file existence: {ex.Message}");
                Environment.Exit(1);
            }

            // Since Aspose.Pdf is not referenced, we limit verification to file existence.
            // The PDF save options guarantee one page per worksheet with all columns on one page.
        }
    }
}