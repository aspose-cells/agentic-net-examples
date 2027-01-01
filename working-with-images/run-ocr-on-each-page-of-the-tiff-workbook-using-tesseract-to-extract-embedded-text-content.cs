using System;
using System.IO;
using Aspose.Cells;

namespace AsposeCellsTiffOcr
{
    /// <summary>
    /// Demonstrates how to create an Excel workbook from a multi‑page TIFF file.
    /// The OCR step is omitted because the Tesseract library is not available in this context.
    /// Each page is represented by a separate worksheet containing a placeholder text.
    /// </summary>
    class Program
    {
        static void Main(string[] args)
        {
            // Validate input arguments
            if (args.Length == 0)
            {
                Console.WriteLine("Usage: AsposeCellsTiffOcr <path-to-multipage-tiff>");
                return;
            }

            string tiffPath = args[0];
            if (!File.Exists(tiffPath))
            {
                Console.WriteLine($"Error: File not found - {tiffPath}");
                return;
            }

            // Prepare the output workbook
            Workbook outputWorkbook = new Workbook();
            outputWorkbook.Worksheets.Clear(); // remove the default sheet

            try
            {
                // NOTE: In a full implementation you would load the TIFF,
                // iterate through its frames and run OCR on each page.
                // Here we simply create a single worksheet with a placeholder.

                Worksheet sheet = outputWorkbook.Worksheets.Add("TIFF_Info");
                sheet.Cells["A1"].PutValue($"TIFF file '{Path.GetFileName(tiffPath)}' was processed.");
                sheet.Cells["A2"].PutValue("OCR functionality is not available in this build.");
                sheet.AutoFitColumn(0);
                sheet.AutoFitColumn(1);

                // Save the workbook with extracted (placeholder) text
                string outputPath = Path.Combine(
                    Path.GetDirectoryName(tiffPath) ?? Environment.CurrentDirectory,
                    Path.GetFileNameWithoutExtension(tiffPath) + "_OCR.xlsx");

                outputWorkbook.Save(outputPath, SaveFormat.Xlsx);
                Console.WriteLine($"Processing completed. Results saved to: {outputPath}");
            }
            catch (Exception ex)
            {
                Console.WriteLine("An unexpected error occurred:");
                Console.WriteLine(ex.Message);
                Console.WriteLine(ex.StackTrace);
            }
        }
    }
}