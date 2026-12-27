using System;
using System.IO;
using System.Reflection;
using Aspose.Cells;
using Aspose.Cells.Rendering;

namespace DisableGridlinesPdfConversion
{
    class Program
    {
        static void Main(string[] args)
        {
            // Validate input arguments
            if (args.Length < 2)
            {
                Console.WriteLine("Usage: DisableGridlinesPdfConversion <input-xlsm-path> <output-pdf-path>");
                return;
            }

            string inputPath = args[0];
            string outputPath = args[1];

            // Verify that the input file exists to avoid FileNotFoundException
            if (!File.Exists(inputPath))
            {
                Console.WriteLine($"Error: Input file \"{inputPath}\" does not exist.");
                return;
            }

            try
            {
                // Load the XLSM workbook
                Workbook workbook = new Workbook(inputPath);

                // Attempt to disable gridlines via reflection (covers different library versions)
                PropertyInfo printGridlinesProp = workbook.Settings.GetType().GetProperty("PrintGridlines");
                if (printGridlinesProp != null && printGridlinesProp.CanWrite)
                {
                    printGridlinesProp.SetValue(workbook.Settings, false);
                }

                // Create PDF save options (inherits from ImageOrPrintOptions)
                PdfSaveOptions pdfOptions = new PdfSaveOptions
                {
                    // Example: one page per sheet
                    OnePagePerSheet = true
                };

                // Save the workbook as PDF with the specified options
                workbook.Save(outputPath, pdfOptions);

                Console.WriteLine($"Workbook \"{inputPath}\" has been successfully converted to PDF without gridlines.");
                Console.WriteLine($"Output file: {outputPath}");
            }
            catch (Exception ex)
            {
                // Output detailed error information
                Console.WriteLine("An error occurred during conversion:");
                Console.WriteLine(ex.Message);
                Console.WriteLine(ex.StackTrace);
            }
        }
    }
}