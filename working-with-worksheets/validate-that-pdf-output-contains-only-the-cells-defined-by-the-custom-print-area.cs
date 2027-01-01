using System;
using System.Collections.Generic;
using System.IO;
using System.Text;
using Aspose.Cells;
using Aspose.Cells.Rendering;

namespace ValidatePdfPrintArea
{
    class Program
    {
        static void Main(string[] args)
        {
            // Paths for temporary files
            string workbookPath = "sample.xlsx";
            string pdfPath = "output.pdf";

            try
            {
                // ------------------------------------------------------------
                // 1. Create a workbook with data inside and outside the print area
                // ------------------------------------------------------------
                Workbook workbook = new Workbook();
                Worksheet sheet = workbook.Worksheets[0];

                // Fill cells inside the intended print area (A1:C3)
                sheet.Cells["A1"].PutValue("Header1");
                sheet.Cells["B1"].PutValue("Header2");
                sheet.Cells["C1"].PutValue("Header3");
                sheet.Cells["A2"].PutValue(10);
                sheet.Cells["B2"].PutValue(20);
                sheet.Cells["C2"].PutValue(30);
                sheet.Cells["A3"].PutValue(40);
                sheet.Cells["B3"].PutValue(50);
                sheet.Cells["C3"].PutValue(60);

                // Fill cells outside the intended print area (D1, A5, etc.)
                sheet.Cells["D1"].PutValue("Outside1");
                sheet.Cells["A5"].PutValue("Outside2");
                sheet.Cells["E10"].PutValue("Outside3");

                // ------------------------------------------------------------
                // 2. Define a custom print area (A1:C3)
                // ------------------------------------------------------------
                sheet.PageSetup.PrintArea = "A1:C3";

                // ------------------------------------------------------------
                // 3. Save the workbook to PDF using PdfSaveOptions
                // ------------------------------------------------------------
                PdfSaveOptions pdfOptions = new PdfSaveOptions
                {
                    // Ensure that the print area is respected
                    OnePagePerSheet = true
                };

                workbook.Save(pdfPath, pdfOptions);
                Console.WriteLine($"Workbook saved to PDF: {pdfPath}");

                // ------------------------------------------------------------
                // 4. Validate PDF content
                // ------------------------------------------------------------
                // Expected texts (inside print area)
                List<string> expectedTexts = new List<string>
                {
                    "Header1", "Header2", "Header3",
                    "10", "20", "30",
                    "40", "50", "60"
                };

                // Unexpected texts (outside print area)
                List<string> unexpectedTexts = new List<string>
                {
                    "Outside1", "Outside2", "Outside3"
                };

                // Ensure the PDF file exists before attempting to read it
                if (!File.Exists(pdfPath))
                {
                    Console.WriteLine("PDF file was not created.");
                    return;
                }

                // Extract text from the PDF by reading its raw bytes.
                // This simple approach works for many PDFs where text is stored as plain strings.
                string extractedText;
                try
                {
                    byte[] pdfBytes = File.ReadAllBytes(pdfPath);
                    extractedText = Encoding.UTF8.GetString(pdfBytes);
                }
                catch (Exception ex)
                {
                    Console.WriteLine($"Error reading PDF file: {ex.Message}");
                    return;
                }

                // Helper function to check presence of all items
                bool ContainsAll(IEnumerable<string> items, string source, out List<string> missing)
                {
                    missing = new List<string>();
                    foreach (var item in items)
                    {
                        if (!source.Contains(item, StringComparison.Ordinal))
                            missing.Add(item);
                    }
                    return missing.Count == 0;
                }

                // Helper function to ensure none of the items are present
                bool ContainsNone(IEnumerable<string> items, string source, out List<string> found)
                {
                    found = new List<string>();
                    foreach (var item in items)
                    {
                        if (source.Contains(item, StringComparison.Ordinal))
                            found.Add(item);
                    }
                    return found.Count == 0;
                }

                // Validate expected texts are present
                if (ContainsAll(expectedTexts, extractedText, out List<string> missingExpected))
                {
                    Console.WriteLine("All expected cell values are present in the PDF.");
                }
                else
                {
                    Console.WriteLine("Missing expected values in PDF:");
                    foreach (var miss in missingExpected)
                        Console.WriteLine($"  - {miss}");
                }

                // Validate unexpected texts are absent
                if (ContainsNone(unexpectedTexts, extractedText, out List<string> foundUnexpected))
                {
                    Console.WriteLine("No unexpected cell values were found in the PDF.");
                }
                else
                {
                    Console.WriteLine("Unexpected values detected in PDF:");
                    foreach (var found in foundUnexpected)
                        Console.WriteLine($"  - {found}");
                }

                // Final result
                bool success = missingExpected.Count == 0 && foundUnexpected.Count == 0;
                Console.WriteLine(success
                    ? "PDF validation succeeded: only the custom print area is rendered."
                    : "PDF validation failed: content outside the custom print area was detected.");
            }
            catch (Exception ex)
            {
                Console.WriteLine($"An error occurred: {ex.Message}");
            }

            // Clean up temporary files if desired
            // if (File.Exists(workbookPath)) File.Delete(workbookPath);
            // if (File.Exists(pdfPath)) File.Delete(pdfPath);
        }
    }
}