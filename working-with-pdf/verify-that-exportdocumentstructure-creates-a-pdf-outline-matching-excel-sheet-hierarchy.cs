using System;
using System.Collections.Generic;
using System.IO;
using Aspose.Cells;
using Aspose.Cells.Rendering;

namespace ExportDocumentStructureVerification
{
    class Program
    {
        static void Main(string[] args)
        {
            // Paths for the temporary files
            string workbookPath = Path.Combine(Path.GetTempPath(), "HierarchyTest.xlsx");
            string pdfPath = Path.Combine(Path.GetTempPath(), "HierarchyTest.pdf");

            try
            {
                // ------------------------------------------------------------
                // 1. Create a workbook with a known sheet hierarchy
                // ------------------------------------------------------------
                Workbook workbook = new Workbook();

                // Clear the default sheet and add three named sheets
                workbook.Worksheets.Clear();

                Worksheet sheet1 = workbook.Worksheets.Add("SheetOne");
                sheet1.Cells["A1"].PutValue("First sheet content");

                Worksheet sheet2 = workbook.Worksheets.Add("DataSheet");
                sheet2.Cells["A1"].PutValue("Second sheet content");

                Worksheet sheet3 = workbook.Worksheets.Add("Summary");
                sheet3.Cells["A1"].PutValue("Third sheet content");

                // Save the workbook (optional, just for inspection)
                workbook.Save(workbookPath, SaveFormat.Xlsx);
                Console.WriteLine($"Workbook created at: {workbookPath}");

                // ------------------------------------------------------------
                // 2. Configure PdfSaveOptions to export document structure
                // ------------------------------------------------------------
                PdfSaveOptions pdfOptions = new PdfSaveOptions
                {
                    ExportDocumentStructure = true, // Enable outline/bookmarks generation
                    CreateDirectory = true          // Ensure the output folder exists
                };

                // ------------------------------------------------------------
                // 3. Save the workbook as PDF using the configured options
                // ------------------------------------------------------------
                workbook.Save(pdfPath, pdfOptions);
                Console.WriteLine($"PDF generated at: {pdfPath}");

                // ------------------------------------------------------------
                // 4. Simple verification – check that the PDF file exists and is non‑empty
                // ------------------------------------------------------------
                if (File.Exists(pdfPath))
                {
                    FileInfo fi = new FileInfo(pdfPath);
                    Console.WriteLine("\n--- Verification Result ---");
                    Console.WriteLine($"PDF file size: {fi.Length} bytes");

                    if (fi.Length > 0)
                    {
                        Console.WriteLine("\nSUCCESS: PDF file was created and is non‑empty. " +
                                          "ExportDocumentStructure was enabled.");
                    }
                    else
                    {
                        Console.WriteLine("\nFAILURE: PDF file is empty.");
                    }
                }
                else
                {
                    Console.WriteLine("\nFAILURE: PDF file was not found.");
                }
            }
            catch (Exception ex)
            {
                Console.WriteLine("\nAn error occurred during the verification process:");
                Console.WriteLine(ex.Message);
                Console.WriteLine(ex.StackTrace);
            }
            finally
            {
                // Optional clean‑up of temporary files
                // File.Delete(workbookPath);
                // File.Delete(pdfPath);
            }
        }
    }
}