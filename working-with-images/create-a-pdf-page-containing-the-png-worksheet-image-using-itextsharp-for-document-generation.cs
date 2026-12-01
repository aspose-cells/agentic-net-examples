// Title: Render an Excel worksheet to a high‑resolution PNG and convert it to PDF with Aspose.Cells in C#
// Common Searches: how to export the first worksheet of an Excel file as a PNG using Aspose.Cells C# | C# code to save an Excel workbook as PDF with Aspose.Cells SaveFormat.Pdf | generate a PDF from an Excel sheet image without using iTextSharp | render Excel sheet to image and then create PDF in .NET | Aspose.Cells render worksheet to PNG then convert to PDF example
// Tags: Aspose.Cells worksheet to PNG rendering | C# save Excel workbook as PDF SaveFormat.Pdf | high‑resolution Excel sheet image generation | convert Excel worksheet image to PDF using Aspose.Cells | SheetRender PNG export Aspose.Cells

using System;
using System.IO;
using Aspose.Cells;
using Aspose.Cells.Rendering;

namespace AsposeCellsPdfWithITextSharp
{
    // The sample loads an Excel workbook, renders the first worksheet to a high‑resolution PNG using Aspose.Cells ImageOrPrintOptions and SheetRender, then saves the same workbook directly as a PDF with SaveFormat.Pdf, handling missing files and optional cleanup of the temporary image.
    class Program
    {
        static void Main(string[] args)
        {
            // Define file paths (adjust as needed)
            string excelPath = "input.xlsx";
            string pngPath = "worksheet.png";
            string pdfPath = "worksheet.pdf";

            try
            {
                // ------------------------------------------------------------
                // Step 1: Load the Excel workbook and render the first sheet to PNG
                // ------------------------------------------------------------
                if (!File.Exists(excelPath))
                {
                    Console.WriteLine($"Error: Excel file not found at '{excelPath}'.");
                    return;
                }

                // Load workbook
                Workbook workbook = new Workbook(excelPath);
                Worksheet sheet = workbook.Worksheets[0]; // first worksheet

                // Set image rendering options
                ImageOrPrintOptions imgOptions = new ImageOrPrintOptions
                {
                    ImageType = Aspose.Cells.Drawing.ImageType.Png,
                    OnePagePerSheet = true,          // render whole sheet on one page
                    HorizontalResolution = 300,      // optional high resolution
                    VerticalResolution = 300
                };

                // Render to PNG file
                SheetRender renderer = new SheetRender(sheet, imgOptions);
                if (renderer.PageCount == 0)
                {
                    Console.WriteLine("Error: No pages were generated from the worksheet.");
                    return;
                }

                renderer.ToImage(0, pngPath);
                Console.WriteLine($"Worksheet rendered to PNG at '{pngPath}'.");

                // ------------------------------------------------------------
                // Step 2: Save the workbook directly as PDF using Aspose.Cells
                // ------------------------------------------------------------
                // Ensure the output directory exists
                string pdfDir = Path.GetDirectoryName(pdfPath);
                if (!string.IsNullOrEmpty(pdfDir) && !Directory.Exists(pdfDir))
                {
                    Directory.CreateDirectory(pdfDir);
                }

                // Save as PDF
                workbook.Save(pdfPath, SaveFormat.Pdf);
                Console.WriteLine($"PDF created successfully at '{pdfPath}'.");
            }
            catch (Exception ex)
            {
                Console.WriteLine("An unexpected error occurred:");
                Console.WriteLine(ex.Message);
                Console.WriteLine(ex.StackTrace);
            }
            finally
            {
                // Cleanup temporary PNG if desired
                // Uncomment the following lines if you want to delete the intermediate PNG file
                // try
                // {
                //     if (File.Exists(pngPath))
                //         File.Delete(pngPath);
                // }
                // catch { /* ignore cleanup errors */ }
            }
        }
    }
}
