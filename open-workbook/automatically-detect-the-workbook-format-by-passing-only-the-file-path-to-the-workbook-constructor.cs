// Title: Detect workbook format automatically with Aspose.Cells Workbook constructor in C#
// Common Searches: C# Aspose.Cells load workbook from file path and get detected format | How to determine Excel or PDF file type using Aspose.Cells without specifying format | Aspose.Cells Workbook constructor auto-detects file format example in C# | Retrieve workbook.FileFormat after opening a file with Aspose.Cells | Convert an unknown workbook to PDF after format detection with Aspose.Cells
// Tags: Aspose.Cells workbook format detection | Workbook constructor file path detection | C# retrieve FileFormat property | Aspose.Cells convert workbook to PDF | Exception handling for unsupported workbook formats

using System;
using System.IO;
using Aspose.Cells;

namespace WorkbookFormatDetection
{
    // The sample program accepts a file path, verifies the file exists, and creates a Workbook instance using only that path. Aspose.Cells automatically detects the workbook's format, which can be read via the FileFormat property. The detected format is printed, and if the file is not already a PDF, it is saved as a PDF using SaveFormat.Pdf. Comprehensive exception handling reports any errors during loading or conversion.
    class Program
    {
        static void Main(string[] args)
        {
            // Determine the input file path.
            // If a path is supplied as a command‑line argument, use it; otherwise use a sample file name.
            string inputPath = args.Length > 0 ? args[0] : "sample.xlsx";

            if (!File.Exists(inputPath))
            {
                Console.WriteLine($"Error: The file \"{inputPath}\" does not exist.");
                return;
            }

            try
            {
                // The Workbook constructor that takes only a file path automatically detects the format.
                using (Workbook workbook = new Workbook(inputPath))
                {
                    // The FileFormat property tells us which format was detected.
                    FileFormatType detectedFormat = workbook.FileFormat;

                    Console.WriteLine($"File \"{Path.GetFileName(inputPath)}\" was loaded successfully.");
                    Console.WriteLine($"Detected format: {detectedFormat}");

                    // Optional: demonstrate that the workbook can be saved to a different format.
                    // Here we convert the workbook to PDF if it is not already a PDF.
                    if (detectedFormat != FileFormatType.Pdf)
                    {
                        string outputPdf = Path.ChangeExtension(inputPath, ".pdf");
                        workbook.Save(outputPdf, SaveFormat.Pdf);
                        Console.WriteLine($"Workbook converted and saved as PDF: {outputPdf}");
                    }
                    else
                    {
                        Console.WriteLine("The workbook is already a PDF; no conversion performed.");
                    }
                }
            }
            catch (Exception ex)
            {
                // Catch any exception (including format‑related errors) and display details.
                Console.WriteLine("An error occurred while processing the workbook:");
                Console.WriteLine(ex.GetType().FullName);
                Console.WriteLine(ex.Message);
                Console.WriteLine(ex.StackTrace);
            }
        }
    }
}
