using System;
using System.IO;
using Aspose.Cells;
using Aspose.Cells.Rendering;

namespace DisableBackgroundImagesOnLargePdf
{
    class Program
    {
        /// <summary>
        /// Entry point of the program.
        /// Usage: DisableBackgroundImagesOnLargePdf.exe <inputExcelPath> <outputPdfPath> <sizeThresholdInBytes>
        /// Example: DisableBackgroundImagesOnLargePdf.exe Book1.xlsx output.pdf 5000000
        /// </summary>
        static void Main(string[] args)
        {
            if (args.Length < 3)
            {
                Console.WriteLine("Insufficient arguments.");
                Console.WriteLine("Usage: <inputExcelPath> <outputPdfPath> <sizeThresholdInBytes>");
                return;
            }

            string inputExcelPath = args[0];
            string outputPdfPath = args[1];
            long sizeThresholdBytes;

            if (!File.Exists(inputExcelPath))
            {
                Console.WriteLine($"Error: Input file \"{inputExcelPath}\" does not exist.");
                return;
            }

            if (!long.TryParse(args[2], out sizeThresholdBytes) || sizeThresholdBytes < 0)
            {
                Console.WriteLine("Error: Size threshold must be a non‑negative integer representing bytes.");
                return;
            }

            try
            {
                // Load the workbook
                Workbook workbook = new Workbook(inputExcelPath);

                // Prepare PDF save options (default options)
                PdfSaveOptions pdfOptions = new PdfSaveOptions
                {
                    // You can customize other options here if needed
                    OnePagePerSheet = false
                };

                // First attempt: save to a memory stream to evaluate size
                using (MemoryStream tempStream = new MemoryStream())
                {
                    workbook.Save(tempStream, pdfOptions);
                    long generatedSize = tempStream.Length;

                    Console.WriteLine($"Initial PDF size (with background images): {generatedSize} bytes.");

                    // If size exceeds threshold, disable background images and re‑save
                    if (generatedSize > sizeThresholdBytes)
                    {
                        Console.WriteLine("PDF size exceeds threshold. Disabling background images...");

                        // Remove background images from all worksheets
                        foreach (Worksheet ws in workbook.Worksheets)
                        {
                            // Worksheet.BackgroundImage may be null; setting to null removes any existing background
                            ws.BackgroundImage = null;
                        }

                        // Optionally, you may also want to down‑sample other images to further reduce size
                        // Example: pdfOptions.SetImageResample(96, 80);
                        // However, the task only requires disabling background images.

                        // Re‑save to the final output file
                        workbook.Save(outputPdfPath, pdfOptions);
                        Console.WriteLine($"PDF saved after disabling background images to \"{outputPdfPath}\".");
                    }
                    else
                    {
                        // Size is within limit; write the original stream to file
                        File.WriteAllBytes(outputPdfPath, tempStream.ToArray());
                        Console.WriteLine($"PDF size is within threshold. Saved to \"{outputPdfPath}\".");
                    }
                }
            }
            catch (Exception ex)
            {
                Console.WriteLine("An error occurred during processing:");
                Console.WriteLine(ex.Message);
                Console.WriteLine(ex.StackTrace);
            }
        }
    }
}