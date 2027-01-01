using System;
using System.IO;
using Aspose.Cells;
using Aspose.Cells.Rendering;
using Aspose.Cells.Drawing;

namespace AsposeCellsPdfSaveDemo
{
    class Program
    {
        static void Main(string[] args)
        {
            // Path for the output PDF
            string outputPdfPath = "EmptyWorkbook.pdf";

            // Ensure the output directory exists
            try
            {
                string outputDir = Path.GetDirectoryName(Path.GetFullPath(outputPdfPath));
                if (!string.IsNullOrEmpty(outputDir) && !Directory.Exists(outputDir))
                {
                    Directory.CreateDirectory(outputDir);
                }
            }
            catch (Exception dirEx)
            {
                Console.WriteLine($"Failed to prepare output directory: {dirEx.Message}");
                return;
            }

            // -----------------------------------------------------------------
            // 1. Create an empty workbook (no data, no worksheets with content)
            // -----------------------------------------------------------------
            Workbook workbook = new Workbook();

            // Aspose.Cells always creates at least one worksheet; keep it empty.
            Worksheet sheet = workbook.Worksheets[0];
            sheet.Cells.Clear();

            // ---------------------------------------------------------------
            // 2. Configure PDF save options.
            //    Do not generate a blank page when there is nothing to print.
            // ---------------------------------------------------------------
            PdfSaveOptions pdfOptions = new PdfSaveOptions
            {
                OnePagePerSheet = true
                // The default for OutputBlankPageWhenNothingToPrint is false,
                // so no additional ImageOptions configuration is required.
            };

            // ---------------------------------------------------------------
            // 3. Attempt to save the workbook as PDF and handle possible CellsException.
            // ---------------------------------------------------------------
            try
            {
                Console.WriteLine("Attempting to save workbook to PDF...");

                // Save the workbook using the configured options.
                workbook.Save(outputPdfPath, pdfOptions);

                Console.WriteLine($"PDF saved successfully to '{outputPdfPath}'.");
            }
            catch (CellsException ex)
            {
                // Handle errors related to the conversion process.
                Console.WriteLine("Caught CellsException while saving PDF.");
                Console.WriteLine($"Message : {ex.Message}");

                // Specific handling for "nothing to print" scenario.
                if (ex.Message.Contains("nothing to print", StringComparison.OrdinalIgnoreCase) ||
                    ex.Message.Contains("no data to render", StringComparison.OrdinalIgnoreCase))
                {
                    Console.WriteLine("The workbook contains no printable content. Generating a placeholder PDF.");
                    try
                    {
                        GeneratePlaceholderPdf(workbook, outputPdfPath);
                    }
                    catch (Exception placeholderEx)
                    {
                        Console.WriteLine($"Failed to create placeholder PDF: {placeholderEx.Message}");
                    }
                }
                else
                {
                    // Re‑throw unexpected errors.
                    throw;
                }
            }
            finally
            {
                // Clean up resources.
                workbook?.Dispose();
            }
        }

        /// <summary>
        /// Generates a minimal PDF containing a single blank page.
        /// This method is used when the original workbook has no printable data.
        /// </summary>
        /// <param name="workbook">The source workbook (used only for its sheet count).</param>
        /// <param name="outputPath">Path where the placeholder PDF will be saved.</param>
        private static void GeneratePlaceholderPdf(Workbook workbook, string outputPath)
        {
            // Configure image options to force a blank page.
            ImageOrPrintOptions imgOptions = new ImageOrPrintOptions
            {
                ImageType = ImageType.Png,
                OnePagePerSheet = true,
                OutputBlankPageWhenNothingToPrint = true
            };

            // Render the first (empty) worksheet to an image.
            SheetRender renderer = new SheetRender(workbook.Worksheets[0], imgOptions);
            using (MemoryStream imgStream = new MemoryStream())
            {
                renderer.ToImage(0, imgStream);
                imgStream.Position = 0;

                // Create a temporary workbook to hold the image.
                using (Workbook placeholderWb = new Workbook())
                {
                    Worksheet placeholderWs = placeholderWb.Worksheets[0];
                    int pictureIndex = placeholderWs.Pictures.Add(0, 0, imgStream);
                    placeholderWs.Pictures[pictureIndex].Placement = PlacementType.FreeFloating;

                    // Save the temporary workbook as PDF.
                    PdfSaveOptions placeholderPdfOptions = new PdfSaveOptions
                    {
                        OnePagePerSheet = true
                    };
                    placeholderWb.Save(outputPath, placeholderPdfOptions);
                }

                Console.WriteLine($"Placeholder PDF created at '{outputPath}'.");
            }
        }
    }
}