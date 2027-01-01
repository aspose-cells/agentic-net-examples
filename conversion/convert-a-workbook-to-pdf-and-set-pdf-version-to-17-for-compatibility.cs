// Title: Convert an Excel workbook to PDF with Aspose.Cells for .NET and set PDF version to 1.7
// Common Searches: C# Aspose.Cells convert XLSX to PDF with PDF 1.7 compatibility | How to specify PDF version when saving a workbook as PDF using Aspose.Cells .NET | Aspose.Cells PdfSaveOptions default PDF version 1.7 example code | Save Excel file as PDF 1.7 in a console application with Aspose.Cells | Create a sample workbook and export to PDF using Aspose.Cells C#
// Tags: Aspose.Cells PdfSaveOptions PDF version | Excel to PDF conversion .NET | Workbook.Save PDF compatibility | C# Aspose.Cells export XLSX to PDF | set PDF 1.7 Aspose.Cells

using System;
using System.IO;
using Aspose.Cells;

namespace WorkbookToPdfConverter
{
    // This C# console program loads an Excel workbook (or creates a sample one if missing), configures PdfSaveOptions—whose default PDF version is 1.7—and saves the workbook as a PDF file using Aspose.Cells for .NET.
    class Program
    {
        static void Main(string[] args)
        {
            // Input and output file paths
            string inputPath = "input.xlsx";
            string outputPath = "output.pdf";

            try
            {
                // Ensure the input workbook exists; if not, create a simple sample workbook.
                if (!File.Exists(inputPath))
                {
                    Console.WriteLine($"Input file \"{inputPath}\" not found. Creating a sample workbook.");
                    CreateSampleWorkbook(inputPath);
                }

                // Load the workbook
                Workbook workbook = new Workbook(inputPath);
                Console.WriteLine($"Loaded workbook \"{inputPath}\" successfully.");

                // Configure PDF save options (default PDF version is 1.7)
                PdfSaveOptions pdfOptions = new PdfSaveOptions();

                // Save the workbook as PDF with the specified options
                workbook.Save(outputPath, pdfOptions);
                Console.WriteLine($"Workbook has been converted to PDF and saved as \"{outputPath}\".");
            }
            catch (Exception ex)
            {
                Console.Error.WriteLine("An error occurred during conversion:");
                Console.Error.WriteLine(ex.Message);
                Console.Error.WriteLine(ex.StackTrace);
            }
        }

        /// <param name="path">The file path where the workbook will be saved.</param>
        private static void CreateSampleWorkbook(string path)
        {
            try
            {
                Workbook wb = new Workbook();
                Worksheet ws = wb.Worksheets[0];

                ws.Cells["A1"].PutValue("Sample Data");
                ws.Cells["A2"].PutValue(DateTime.Now);
                ws.Cells["B1"].PutValue("Number");
                ws.Cells["B2"].PutValue(12345);
                ws.Cells["C1"].PutValue("Formula");
                ws.Cells["C2"].Formula = "=SUM(B2)";

                // Calculate formulas so that the result is stored
                wb.CalculateFormula();

                wb.Save(path, SaveFormat.Xlsx);
                Console.WriteLine($"Sample workbook created at \"{path}\".");
            }
            catch (Exception ex)
            {
                Console.Error.WriteLine("Failed to create sample workbook:");
                Console.Error.WriteLine(ex.Message);
            }
        }
    }
}
