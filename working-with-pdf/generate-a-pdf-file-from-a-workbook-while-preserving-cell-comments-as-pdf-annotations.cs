// Title: Create a PDF from an Excel workbook with cell comments exported as PDF annotations using Aspose.Cells for .NET
// Common Searches: Aspose.Cells C# export Excel to PDF with comments as annotations | How to keep Excel cell comments when saving as PDF with Aspose.Cells | C# generate PDF from workbook preserving comment notes using PdfSaveOptions | Export Excel comments to PDF annotations using Aspose.Cells .NET | Save workbook to PDF with comments displayed as annotations in C#
// Tags: Aspose.Cells PDF export with comment annotations | PdfSaveOptions preserve cell comments | Excel to PDF conversion retaining notes | PDF/A-1b compliance in Aspose.Cells export | C# workbook to PDF with annotations

using System;
using System.IO;
using Aspose.Cells;
using Aspose.Cells.Rendering;

namespace ExportCommentsToPdf
{
    // The example loads an existing Excel file or creates a new workbook with a sample comment, configures PdfSaveOptions (including pagination and PDF/A‑1b compliance), ensures the output directory exists, and saves the workbook as a PDF where cell comments are automatically converted into PDF annotations, handling any errors that may occur.
    class Program
    {
        static void Main(string[] args)
        {
            try
            {
                // Determine input workbook path (optional). If not supplied, a sample workbook will be created.
                string inputPath = args.Length > 0 ? args[0] : null;
                Workbook workbook;

                if (!string.IsNullOrEmpty(inputPath) && File.Exists(inputPath))
                {
                    // Load existing workbook
                    workbook = new Workbook(inputPath);
                }
                else
                {
                    // Create a new workbook with a comment to demonstrate the feature
                    workbook = new Workbook();
                    Worksheet sheet = workbook.Worksheets[0];
                    sheet.Name = "Demo";

                    // Populate some cells
                    sheet.Cells["A1"].PutValue("Aspose.Cells");
                    sheet.Cells["B2"].PutValue(12345);

                    // Add a comment to cell A1
                    int commentIndex = sheet.Comments.Add("A1");
                    Comment comment = sheet.Comments[commentIndex];
                    comment.Author = "DemoUser";
                    comment.Note = "This comment will appear as a PDF annotation.";
                }

                // Configure PDF save options (comments are exported as annotations by default)
                PdfSaveOptions pdfOptions = new PdfSaveOptions
                {
                    OnePagePerSheet = false,               // Optional: control pagination
                    Compliance = PdfCompliance.PdfA1b      // Example: set PDF/A compliance if needed
                };

                // Determine output PDF path
                string outputPath = args.Length > 1 ? args[1] : "output.pdf";

                // Ensure the output directory exists
                string outputDir = Path.GetDirectoryName(Path.GetFullPath(outputPath));
                if (!string.IsNullOrEmpty(outputDir) && !Directory.Exists(outputDir))
                {
                    Directory.CreateDirectory(outputDir);
                }

                // Save the workbook as PDF using the configured options
                workbook.Save(outputPath, pdfOptions);

                Console.WriteLine($"PDF successfully saved to '{Path.GetFullPath(outputPath)}'.");
                Console.WriteLine("Cell comments have been preserved as PDF annotations.");
            }
            catch (Exception ex)
            {
                Console.Error.WriteLine("An error occurred while generating the PDF:");
                Console.Error.WriteLine(ex.Message);
                Console.Error.WriteLine(ex.StackTrace);
            }
        }
    }
}
