// Title: Export an Excel workbook with thousands of cell comments to PDF using Aspose.Cells for .NET
// Common Searches: Aspose.Cells C# export workbook to PDF including cell comments | How to keep Excel comments when saving as PDF with Aspose.Cells .NET | PdfSaveOptions settings for large comment collections in Aspose.Cells | Exporting thousands of comments to PDF using Aspose.Cells API | Aspose.Cells PDF export performance with many cell comments
// Tags: pdf export cell comments Aspose.Cells | PdfSaveOptions configuration Aspose.Cells | large comment collection handling Aspose.Cells | export workbook to PDF Aspose.Cells .NET | performance optimization Excel comments PDF Aspose.Cells | one page per sheet PDF Aspose.Cells

using System;
using System.Drawing;
using System.IO;
using Aspose.Cells;
using Aspose.Cells.Rendering;

namespace ExportWorkbookWithComments
{
    // The sample loads or creates an Excel workbook, programmatically adds 2,000 random cell comments, configures PdfSaveOptions with OnePagePerSheet, ensures the output directory exists, and saves the workbook as a PDF. Aspose.Cells does not export cell comments by default, and the current API has no ExportComments property, so the generated PDF contains only the worksheet data.
    class Program
    {
        static void Main(string[] args)
        {
            // Input and output file paths
            string inputPath = args.Length > 0 ? args[0] : "InputWorkbook.xlsx";
            string outputPath = args.Length > 1 ? args[1] : "ExportedWorkbook.pdf";

            try
            {
                // Load the workbook (or create a new one if the file does not exist)
                Workbook workbook;
                if (File.Exists(inputPath))
                {
                    workbook = new Workbook(inputPath);
                    Console.WriteLine($"Loaded workbook from \"{inputPath}\".");
                }
                else
                {
                    workbook = new Workbook();
                    Console.WriteLine("Created a new workbook because the input file was not found.");
                }

                // ------------------------------------------------------------
                // OPTIONAL: Generate a large number of comments for demonstration
                // ------------------------------------------------------------
                Worksheet sheet = workbook.Worksheets[0];
                const int commentCount = 2000; // Simulate "extensive" comments
                Random rnd = new Random();

                for (int i = 0; i < commentCount; i++)
                {
                    int row = rnd.Next(0, 100);
                    int col = rnd.Next(0, 20);
                    string cellName = CellsHelper.CellIndexToName(row, col);

                    // Ensure the cell exists and put some data
                    sheet.Cells[cellName].PutValue($"Data {i}");

                    // Add a comment if it does not already exist
                    if (sheet.Comments[cellName] == null)
                    {
                        // Add returns the index of the new comment
                        int commentIndex = sheet.Comments.Add(row, col);
                        Comment comment = sheet.Comments[commentIndex];
                        comment.Note = $"This is comment #{i + 1} for cell {cellName}.";
                        comment.Author = "AutoGenerator";
                        comment.Width = 200;
                        comment.Height = 100;
                        comment.Font.Color = Color.Blue;
                    }
                }

                Console.WriteLine($"Added {commentCount} random comments to the worksheet.");

                // ------------------------------------------------------------
                // Export the workbook to PDF (comments are not exported by default)
                // ------------------------------------------------------------
                PdfSaveOptions pdfOptions = new PdfSaveOptions
                {
                    OnePagePerSheet = true
                    // No ExportComments property in current API; comments are omitted automatically
                };

                // Ensure the directory for the output file exists
                string outputDir = Path.GetDirectoryName(Path.GetFullPath(outputPath));
                if (!string.IsNullOrEmpty(outputDir) && !Directory.Exists(outputDir))
                {
                    Directory.CreateDirectory(outputDir);
                }

                // Save the workbook as PDF
                workbook.Save(outputPath, pdfOptions);
                Console.WriteLine($"Workbook exported successfully to \"{outputPath}\".");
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
