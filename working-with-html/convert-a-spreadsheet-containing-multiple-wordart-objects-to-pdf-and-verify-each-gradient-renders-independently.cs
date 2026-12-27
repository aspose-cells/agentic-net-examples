using System;
using System.Collections.Generic;
using System.IO;
using Aspose.Cells;
using Aspose.Cells.Drawing;
using Aspose.Cells.Rendering;

namespace WordArtPdfConversion
{
    class Program
    {
        /// <summary>
        /// Entry point of the program.
        /// Expected arguments:
        ///   0 - Path to the input Excel file containing WordArt objects.
        ///   1 - (Optional) Path to the output PDF file. If omitted, a PDF with the same name as the input file will be created.
        /// </summary>
        static void Main(string[] args)
        {
            try
            {
                // -----------------------------------------------------------------
                // Validate input arguments
                // -----------------------------------------------------------------
                if (args.Length == 0)
                {
                    Console.WriteLine("Usage: WordArtPdfConversion <input_excel_path> [output_pdf_path]");
                    return;
                }

                string inputPath = args[0];
                if (!File.Exists(inputPath))
                {
                    Console.WriteLine($"Error: Input file \"{inputPath}\" does not exist.");
                    return;
                }

                string outputPath = args.Length >= 2 ? args[1] : Path.ChangeExtension(inputPath, ".pdf");

                // -----------------------------------------------------------------
                // Load the workbook
                // -----------------------------------------------------------------
                Workbook workbook;
                try
                {
                    workbook = new Workbook(inputPath);
                }
                catch (Exception ex)
                {
                    Console.WriteLine($"Failed to load workbook: {ex.Message}");
                    return;
                }

                Console.WriteLine($"Loaded workbook \"{inputPath}\" successfully.");

                // -----------------------------------------------------------------
                // Collect WordArt shapes and verify their gradient fills
                // -----------------------------------------------------------------
                List<Shape> wordArtShapes = new List<Shape>();
                for (int sheetIndex = 0; sheetIndex < workbook.Worksheets.Count; sheetIndex++)
                {
                    Worksheet sheet = workbook.Worksheets[sheetIndex];
                    ShapeCollection shapes = sheet.Shapes;

                    for (int i = 0; i < shapes.Count; i++)
                    {
                        Shape shape = shapes[i];
                        if (shape.IsWordArt)
                        {
                            wordArtShapes.Add(shape);
                            Console.WriteLine($"Found WordArt shape on sheet \"{sheet.Name}\" (Index: {i}).");

                            // Verify gradient fill (use FillType to detect a gradient)
                            FillFormat fill = shape.Fill;
                            if (fill != null && fill.FillType == FillType.Gradient)
                            {
                                Console.WriteLine("  -> Gradient fill detected.");
                            }
                            else
                            {
                                Console.WriteLine("  -> No gradient fill detected on this WordArt shape.");
                            }
                        }
                    }
                }

                if (wordArtShapes.Count == 0)
                {
                    Console.WriteLine("No WordArt objects were found in the workbook. Exiting.");
                    return;
                }

                // -----------------------------------------------------------------
                // Convert the workbook to PDF
                // -----------------------------------------------------------------
                PdfSaveOptions pdfOptions = new PdfSaveOptions
                {
                    // Ensure each worksheet is rendered on a separate page (default behavior)
                    OnePagePerSheet = false,
                    // Keep the original rendering quality
                    Compliance = PdfCompliance.PdfA1b
                };

                try
                {
                    workbook.Save(outputPath, pdfOptions);
                    Console.WriteLine($"Workbook successfully saved as PDF to \"{outputPath}\".");
                }
                catch (Exception ex)
                {
                    Console.WriteLine($"Failed to save PDF: {ex.Message}");
                    return;
                }

                // -----------------------------------------------------------------
                // Post‑conversion verification (optional)
                // -----------------------------------------------------------------
                try
                {
                    // Attempt to load Aspose.Pdf (optional dependency)
                    var pdfDocumentType = Type.GetType("Aspose.Pdf.Document, Aspose.Pdf");
                    if (pdfDocumentType != null)
                    {
                        dynamic pdfDoc = Activator.CreateInstance(pdfDocumentType, outputPath);
                        int pageCount = pdfDoc?.Pages?.Count ?? 0;
                        Console.WriteLine($"PDF verification: The generated PDF contains {pageCount} page(s).");
                        pdfDoc?.Dispose();
                    }
                    else
                    {
                        Console.WriteLine("Optional PDF verification skipped (Aspose.Pdf not referenced).");
                    }
                }
                catch (Exception ex)
                {
                    Console.WriteLine($"PDF verification failed: {ex.Message}");
                }

                // -----------------------------------------------------------------
                // Summary
                // -----------------------------------------------------------------
                Console.WriteLine($"Total WordArt objects processed: {wordArtShapes.Count}");
                Console.WriteLine("Each WordArt's gradient (if any) was reported before conversion.");
                Console.WriteLine("Conversion completed successfully.");
            }
            catch (Exception ex)
            {
                Console.WriteLine($"Unhandled exception: {ex.Message}");
                Console.WriteLine(ex.StackTrace);
            }
        }
    }
}