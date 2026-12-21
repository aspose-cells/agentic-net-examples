// Title: How to save an XLSX workbook as a PDF with MinimumSize optimization using Aspose.Cells for .NET (C#)
// Common Searches: Aspose.Cells C# set PdfSaveOptions OptimizationType to MinimumSize when converting Excel to PDF | C# code to generate smallest PDF from XLSX using Aspose.Cells PdfSaveOptions | How to reduce PDF file size during Excel to PDF conversion with Aspose.Cells .NET | Example of PdfOptimizationType.MinimumSize in Aspose.Cells PDF export | Saving workbook as PDF with minimum size using Aspose.Cells for .NET
// Tags: PdfSaveOptions MinimumSize optimization | Aspose.Cells Excel to PDF conversion | C# PDF size reduction Aspose.Cells | PdfOptimizationType.MinimumSize usage | save workbook as PDF Aspose.Cells

using System;
using System.IO;
using Aspose.Cells;
using Aspose.Cells.Rendering;

namespace AsposeCellsPdfOptimizationDemo
{
    // This C# example loads or creates an XLSX workbook, configures PdfSaveOptions with OptimizationType = MinimumSize, and saves the workbook as a PDF, demonstrating how to produce the smallest possible PDF output using Aspose.Cells for .NET.
    class Program
    {
        static void Main(string[] args)
        {
            // Define input and output file paths
            string inputPath = "input.xlsx";
            string outputPath = "output.pdf";

            try
            {
                Workbook workbook;

                // Load existing workbook if it exists; otherwise create a new one with sample data
                if (File.Exists(inputPath))
                {
                    Console.WriteLine($"Loading workbook from \"{inputPath}\"...");
                    workbook = new Workbook(inputPath);
                }
                else
                {
                    Console.WriteLine($"Input file \"{inputPath}\" not found. Creating a sample workbook.");
                    workbook = new Workbook();
                    Worksheet sheet = workbook.Worksheets[0];
                    sheet.Name = "SampleData";

                    // Populate some sample data
                    sheet.Cells["A1"].PutValue("Product");
                    sheet.Cells["B1"].PutValue("Quantity");
                    sheet.Cells["C1"].PutValue("Price");
                    sheet.Cells["A2"].PutValue("Apple");
                    sheet.Cells["B2"].PutValue(10);
                    sheet.Cells["C2"].PutValue(0.5);
                    sheet.Cells["A3"].PutValue("Banana");
                    sheet.Cells["B3"].PutValue(20);
                    sheet.Cells["C3"].PutValue(0.3);
                    sheet.Cells["A4"].PutValue("Total");
                    sheet.Cells["B4"].Formula = "=SUM(B2:B3)";
                    sheet.Cells["C4"].Formula = "=SUMPRODUCT(B2:B3,C2:C3)";

                    // Calculate formulas so that values are stored
                    workbook.CalculateFormula();

                    // Optionally save the generated XLSX for reference
                    workbook.Save(inputPath, SaveFormat.Xlsx);
                    Console.WriteLine($"Sample workbook saved as \"{inputPath}\".");
                }

                // Create PDF save options and set optimization type to MinimumSize
                PdfSaveOptions pdfOptions = new PdfSaveOptions
                {
                    OptimizationType = PdfOptimizationType.MinimumSize
                };

                // Save the workbook as PDF using the specified options
                Console.WriteLine($"Saving workbook as PDF to \"{outputPath}\" with MinimumSize optimization...");
                workbook.Save(outputPath, pdfOptions);
                Console.WriteLine("PDF file saved successfully.");
            }
            catch (Exception ex)
            {
                Console.Error.WriteLine("An error occurred during processing:");
                Console.Error.WriteLine(ex.Message);
                Console.Error.WriteLine(ex.StackTrace);
            }
        }
    }
}
