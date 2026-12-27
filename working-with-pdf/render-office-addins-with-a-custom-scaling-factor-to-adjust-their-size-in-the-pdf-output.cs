using System;
using System.IO;
using Aspose.Cells;
using Aspose.Cells.Rendering;   // Required for PdfCompliance enum

namespace OfficeAddInPdfScalingDemo
{
    class Program
    {
        /// <summary>
        /// Entry point of the demo.
        /// This program loads an Excel workbook that may contain Office Add‑Ins (e.g., embedded web objects or shapes),
        /// applies a custom scaling factor to the rendering process, and saves the result as a PDF file.
        /// The scaling factor is set via the Zoom property of each worksheet's PageSetup.
        /// </summary>
        static void Main(string[] args)
        {
            // Define input and output paths.
            // Adjust these paths as needed for your environment.
            string inputPath = "input.xlsx";
            string outputPath = "output_scaled.pdf";

            // Verify that the input file exists.
            if (!File.Exists(inputPath))
            {
                Console.WriteLine($"Error: Input file \"{inputPath}\" not found.");
                return;
            }

            try
            {
                // Load the workbook.
                Workbook workbook = new Workbook(inputPath);

                // Define a custom scaling factor (percentage). Must be an integer between 10 and 400.
                int customScalePercent = 150; // 150% scaling (increase size by 1.5x)

                // Apply the scaling factor to each worksheet.
                foreach (Worksheet sheet in workbook.Worksheets)
                {
                    sheet.PageSetup.Zoom = customScalePercent;
                }

                // Configure PDF save options.
                PdfSaveOptions pdfOptions = new PdfSaveOptions
                {
                    OnePagePerSheet = false,               // Keep original pagination.
                    Compliance = PdfCompliance.PdfA1b      // Optional: PDF/A compliance.
                };

                // Save the workbook to PDF using the custom scaling factor.
                workbook.Save(outputPath, pdfOptions);

                Console.WriteLine($"PDF successfully saved to \"{outputPath}\" with a scaling factor of {customScalePercent}%.");
            }
            catch (Exception ex)
            {
                // Output any errors that occur during processing.
                Console.WriteLine("An error occurred while converting the workbook to PDF:");
                Console.WriteLine(ex.Message);
                Console.WriteLine(ex.StackTrace);
            }
        }
    }
}