using System;
using System.IO;
using Aspose.Cells;

namespace AsposeCellsPdfExport
{
    class Program
    {
        static void Main(string[] args)
        {
            // Determine input and output file paths
            string inputPath;
            string outputPath;

            if (args.Length >= 2)
            {
                inputPath = args[0];
                outputPath = args[1];
            }
            else
            {
                // Default file names in the executable's directory
                string exeDir = AppDomain.CurrentDomain.BaseDirectory;
                inputPath = Path.Combine(exeDir, "sample.xlsx");
                outputPath = Path.Combine(exeDir, "sample.pdf");
            }

            try
            {
                Workbook workbook;

                // Load existing workbook if it exists, otherwise create a new one with sample data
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
                    sheet.Name = "Data";

                    // Populate some sample data
                    sheet.Cells["A1"].PutValue("Product");
                    sheet.Cells["B1"].PutValue("Quantity");
                    sheet.Cells["A2"].PutValue("Apples");
                    sheet.Cells["B2"].PutValue(150);
                    sheet.Cells["A3"].PutValue("Oranges");
                    sheet.Cells["B3"].PutValue(200);

                    // Add a comment to cell A2
                    int commentIndex = sheet.Comments.Add("A2");
                    Comment comment = sheet.Comments[commentIndex];
                    comment.Author = "John Doe";
                    comment.Note = "Seasonal discount applied.";
                }

                // Configure PDF save options (comments are exported by default)
                PdfSaveOptions pdfOptions = new PdfSaveOptions
                {
                    OnePagePerSheet = false // Optional: fit each sheet on a single page if desired
                    // Compliance property omitted for compatibility with all library versions
                };

                // Ensure the output directory exists (if any)
                string outputDir = Path.GetDirectoryName(outputPath);
                if (!string.IsNullOrEmpty(outputDir) && !Directory.Exists(outputDir))
                {
                    Directory.CreateDirectory(outputDir);
                }

                // Save the workbook as PDF with the specified options
                Console.WriteLine($"Saving PDF to \"{outputPath}\"...");
                workbook.Save(outputPath, pdfOptions);

                Console.WriteLine("PDF generation completed successfully.");
            }
            catch (Exception ex)
            {
                Console.Error.WriteLine("An error occurred during PDF generation:");
                Console.Error.WriteLine(ex.Message);
                Console.Error.WriteLine(ex.StackTrace);
            }
        }
    }
}